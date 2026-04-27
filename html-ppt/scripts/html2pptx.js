#!/usr/bin/env node
/**
 * html2pptx.js — Hybrid PPT generator
 * 
 * Renders slide backgrounds as HTML → PNG screenshots (with CSS gradients, shadows, rounded corners),
 * then overlays editable text via pptxgenjs.
 *
 * Usage: node html2pptx.js <input.json> [output.pptx]
 */

const fs = require("fs");
const path = require("path");
const puppeteer = require("/home/claude/.npm-global/lib/node_modules/@mermaid-js/mermaid-cli/node_modules/puppeteer");
const pptxgen = require("pptxgenjs");

const W = 1920, H = 1080, IW = 10, IH = 5.625;
const px = (v, a) => a === "x" ? (v / W) * IW : (v / H) * IH;

// ── CSS reset shared by all slides ──
const RESET = `* { margin:0; padding:0; box-sizing:border-box; }
body { width:${W}px; height:${H}px; overflow:hidden; }`;

// ── Helper: generate a text entry for pptxgenjs overlay ──
function T(x, y, w, h, text, opts = {}) {
  return { x, y, w, h, text, fontSize: opts.fs || 14, color: opts.c || "FFFFFF",
    fontFace: opts.ff || "Calibri", bold: !!opts.b, align: opts.a || "left",
    valign: opts.va || "middle", italic: !!opts.i };
}

// ══════════════════════════════════════════════════════════
// TEMPLATE REGISTRY
// Each template: { html(th, d, show), texts(th, d) }
// th = theme colors (hex WITHOUT #), d = slide data
// show = true for preview (text visible), false for bg export
// ══════════════════════════════════════════════════════════

const TEMPLATES = {};

// ── Shared HTML helpers ──
function thC(th, key) { return "#" + (th[key] || "FFFFFF"); }
function vis(show) { return show ? "visible" : "hidden"; }

function titleBarHtml(th, title, show) {
  return `<div style="position:absolute;left:0;top:0;right:0;height:130px;
    background:linear-gradient(135deg, ${thC(th,'primary')}, ${thC(th,'primary')}dd);
    display:flex;align-items:center;padding:0 80px;">
    <div style="width:5px;height:40px;background:${thC(th,'secondary')};margin-right:20px;border-radius:2px;"></div>
    <span style="font-size:36px;font-weight:bold;color:${thC(th,'accent')};font-family:Georgia,serif;visibility:${vis(show)};">${title||''}</span>
  </div>`;
}

function pageBadgeHtml(th, num, show) {
  return `<div style="position:absolute;right:40px;bottom:28px;width:38px;height:38px;border-radius:50%;
    background:${thC(th,'secondary')};display:flex;align-items:center;justify-content:center;
    font-size:14px;color:white;font-weight:bold;visibility:${vis(show)};">${num}</div>`;
}

function cardCss(th) {
  return `background:white;border-radius:12px;padding:32px;position:relative;overflow:hidden;
    box-shadow:0 2px 16px rgba(0,0,0,0.07);border:1px solid #e8e8e8;`;
}

function cardTopAccent(th) {
  return `content:'';position:absolute;top:0;left:0;right:0;height:4px;
    background:${thC(th,'secondary')};border-radius:12px 12px 0 0;`;
}

// ── 1. cover_pro ──
TEMPLATES.cover_pro = {
  html(th, d, show) {
    const s = vis(show);
    const stats = (d.bottom_stats||[]).map(st =>
      `<div style="display:flex;align-items:center;gap:12px;">
        <div style="width:10px;height:10px;border-radius:50%;background:${thC(th,'secondary')};"></div>
        <span style="font-size:17px;color:${thC(th,'secondary')};letter-spacing:1px;visibility:${s};">${st.text}</span>
      </div>`).join('');
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Calibri,Arial,sans-serif; }
    </style></head><body>
      <div style="position:absolute;left:0;top:0;width:42%;height:100%;background:linear-gradient(135deg,${thC(th,'secondary')}15,${thC(th,'secondary')}30);"></div>
      <div style="position:absolute;right:-60px;top:-60px;width:360px;height:360px;border-radius:50%;border:2px solid ${thC(th,'secondary')}33;"></div>
      <div style="position:absolute;right:-20px;top:-20px;width:280px;height:280px;border-radius:50%;border:1px solid ${thC(th,'secondary')}1a;"></div>
      <div style="position:absolute;left:80px;top:38px;font-size:15px;color:${thC(th,'secondary')};letter-spacing:3px;text-transform:uppercase;border-left:3px solid ${thC(th,'secondary')};padding-left:12px;visibility:${s};">${d.department||''}</div>
      <div style="position:absolute;left:80px;top:180px;width:85%;font-size:72px;font-weight:bold;color:${thC(th,'accent')};font-family:Georgia,serif;line-height:1.15;visibility:${s};">${(d.title||'').replace(/\n/g,'<br>')}</div>
      <div style="position:absolute;left:80px;top:510px;display:flex;align-items:center;gap:20px;visibility:${s};">
        <div style="width:60px;height:2px;background:${thC(th,'secondary')};"></div>
        <span style="font-size:26px;color:${thC(th,'secondary')};">${d.subtitle||''}</span>
      </div>
      <div style="position:absolute;bottom:0;left:0;right:0;height:90px;border-top:1px solid ${thC(th,'secondary')}33;display:flex;align-items:center;padding:0 80px;gap:50px;">
        ${stats}
        <span style="margin-left:auto;font-size:17px;color:${thC(th,'secondary')};letter-spacing:2px;visibility:${s};">${d.date||''}</span>
      </div>
    </body></html>`;
  },
  texts(th, d) {
    const t = [
      T(80,38,600,28, d.department||'', {fs:11, c:th.secondary, b:false}),
      T(80,180,1600,300, (d.title||'').replace(/\n/g,'\n'), {fs:54, c:th.accent, ff:'Georgia', b:true}),
      T(160,510,1400,45, d.subtitle||'', {fs:20, c:th.secondary}),
      T(1600,1000,250,30, d.date||'', {fs:13, c:th.secondary, a:'right'}),
    ];
    (d.bottom_stats||[]).forEach((st,i) => {
      t.push(T(100+i*280, 1000, 250, 30, st.text, {fs:12, c:th.secondary}));
    });
    return t;
  }
};

// ── 2. section_break ──
TEMPLATES.section_break = {
  html(th, d, show) {
    const s = vis(show);
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Georgia,serif; }
    </style></head><body>
      <div style="position:absolute;left:-40px;top:80px;font-size:280px;font-weight:bold;color:${thC(th,'secondary')}18;line-height:1;visibility:${s};">${d.section_number||''}</div>
      <div style="position:absolute;right:50px;top:12%;width:4px;height:70%;background:${thC(th,'secondary')}44;border-radius:2px;"></div>
      <div style="position:absolute;left:80px;top:420px;font-size:44px;font-weight:bold;color:${thC(th,'accent')};visibility:${s};">${d.title||''}</div>
      <div style="position:absolute;left:80px;top:500px;font-size:20px;color:${thC(th,'secondary')};visibility:${s};">${d.subtitle||''}</div>
    </body></html>`;
  },
  texts(th, d) {
    return [
      T(0,80,700,300, d.section_number||'', {fs:180, c:th.secondary+'30', ff:'Georgia', b:true, a:'center'}),
      T(80,420,1400,60, d.title||'', {fs:36, c:th.accent, ff:'Georgia', b:true}),
      T(80,500,1400,40, d.subtitle||'', {fs:16, c:th.secondary}),
    ];
  }
};

// ── 3. card_grid ──
TEMPLATES.card_grid = {
  html(th, d, show) {
    const s = vis(show);
    const cards = d.cards||[];
    const cols = d.columns||3;
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:#F5F5F5; font-family:Calibri,Arial,sans-serif; }
      .card { ${cardCss(th)} }
      .card::before { ${cardTopAccent(th)} }
      .icon { width:44px;height:44px;border-radius:10px;background:${thC(th,'secondary')}18;display:flex;align-items:center;justify-content:center;margin-bottom:14px; }
      .dot { width:18px;height:18px;border-radius:50%;background:${thC(th,'secondary')}; }
    </style></head><body>
      ${titleBarHtml(th, d.title, show)}
      <div style="position:absolute;left:60px;top:160px;right:60px;bottom:36px;display:grid;grid-template-columns:repeat(${cols},1fr);gap:22px;">
        ${cards.map(c => `<div class="card"><div class="icon"><div class="dot"></div></div>
          <div style="font-size:20px;font-weight:bold;color:#1a1a2e;margin-bottom:8px;visibility:${s};">${c.heading||''}</div>
          <div style="font-size:14px;color:#666;line-height:1.65;visibility:${s};">${c.text||''}</div>
        </div>`).join('')}
      </div>
      ${pageBadgeHtml(th, d.page, show)}
    </body></html>`;
  },
  texts(th, d) {
    const cards = d.cards||[], cols = d.columns||3;
    const gL=60, gT=160, gR=60, gB=36, gap=22;
    const gW=W-gL-gR, gH=H-gT-gB;
    const rows=Math.ceil(cards.length/cols);
    const cW=(gW-(cols-1)*gap)/cols, cH=(gH-(rows-1)*gap)/rows;
    const t = [T(110,36,1500,58, d.title||'', {fs:28, c:th.accent, ff:'Georgia', b:true})];
    cards.forEach((c,i) => {
      const col=i%cols, row=Math.floor(i/cols);
      const cx=gL+col*(cW+gap), cy=gT+row*(cH+gap);
      t.push(T(cx+32, cy+70, cW-64, 30, c.heading||'', {fs:16, c:'1A1A2E', b:true}));
      t.push(T(cx+32, cy+108, cW-64, cH-140, c.text||'', {fs:11, c:'666666', va:'top'}));
    });
    return t;
  }
};

// ── 4. kpi_dashboard ──
TEMPLATES.kpi_dashboard = {
  html(th, d, show) {
    const s = vis(show);
    const kpis = d.kpis||[];
    const details = d.detail_cards||[];
    const kC = kpis.length, dC = details.length;
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:#F5F5F5; font-family:Calibri,Arial,sans-serif; }
      .card { ${cardCss(th)} }
      .card::before { ${cardTopAccent(th)} }
    </style></head><body>
      ${titleBarHtml(th, d.title, show)}
      <div style="position:absolute;left:50px;top:160px;right:50px;height:120px;display:flex;gap:16px;">
        ${kpis.map(k => `<div style="flex:1;background:${thC(th,'primary')};border-radius:10px;display:flex;flex-direction:column;align-items:center;justify-content:center;">
          <span style="font-size:42px;font-weight:bold;color:${thC(th,'accent')};font-family:Georgia,serif;visibility:${s};">${k.value||''}</span>
          <span style="font-size:13px;color:${thC(th,'secondary')};margin-top:4px;visibility:${s};">${k.label||''}</span>
        </div>`).join('')}
      </div>
      <div style="position:absolute;left:50px;top:300px;right:50px;bottom:36px;display:flex;gap:20px;">
        ${details.map(det => `<div class="card" style="flex:1;">
          <div style="font-size:18px;font-weight:bold;color:#1a1a2e;margin-bottom:10px;visibility:${s};">${det.heading||''}</div>
          <div style="font-size:14px;color:#666;line-height:1.65;visibility:${s};">${det.text||''}</div>
        </div>`).join('')}
      </div>
      ${pageBadgeHtml(th, d.page, show)}
    </body></html>`;
  },
  texts(th, d) {
    const kpis=d.kpis||[], dets=d.detail_cards||[];
    const kC=kpis.length, dC=dets.length;
    const kGap=16, kL=50, kR=50, kW=(W-kL-kR-(kC-1)*kGap)/kC;
    const t = [T(110,36,1500,58, d.title||'', {fs:28, c:th.accent, ff:'Georgia', b:true})];
    kpis.forEach((k,i) => {
      const x=kL+i*(kW+kGap);
      t.push(T(x,165,kW,65, k.value||'', {fs:34, c:th.accent, ff:'Georgia', b:true, a:'center'}));
      t.push(T(x,238,kW,25, k.label||'', {fs:11, c:th.secondary, a:'center'}));
    });
    const dGap=20, dL=50, dR=50, dW=(W-dL-dR-(dC-1)*dGap)/dC;
    dets.forEach((det,i) => {
      const x=dL+i*(dW+dGap);
      t.push(T(x+32,320,dW-64,30, det.heading||'', {fs:15, c:'1A1A2E', b:true}));
      t.push(T(x+32,358,dW-64,600, det.text||'', {fs:11, c:'666666', va:'top'}));
    });
    return t;
  }
};

// ── 5. grid_content ──
TEMPLATES.grid_content = {
  html(th, d, show) {
    const s = vis(show);
    const lc = d.left_card||{};
    const rcs = d.right_cards||[];
    const bb = d.bottom_bar;
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Calibri,Arial,sans-serif; }
      .card { background:${thC(th,'bg_light')};border-radius:8px;border:1px solid ${thC(th,'secondary')}33;overflow:hidden; }
    </style></head><body>
      <div style="position:absolute;left:40px;top:28px;display:flex;align-items:center;gap:16px;">
        <div style="width:5px;height:44px;background:${thC(th,'secondary')};border-radius:2px;"></div>
        <span style="font-size:30px;font-weight:bold;color:${thC(th,'accent')};font-family:Georgia,serif;visibility:${s};">${d.title||''}</span>
      </div>
      ${d.subtitle?`<div style="position:absolute;left:65px;top:80px;font-size:14px;color:${thC(th,'text_body')};visibility:${s};">${d.subtitle}</div>`:''}
      <div class="card" style="position:absolute;left:40px;top:115px;width:700px;bottom:${bb?'110':'36'}px;padding:24px;">
        <div style="display:flex;align-items:center;gap:12px;margin-bottom:16px;">
          <div style="background:${thC(th,'secondary')};color:${thC(th,'primary')};font-size:18px;font-weight:bold;padding:6px 14px;border-radius:4px;visibility:${s};">${lc.number||'01'}</div>
          <span style="font-size:18px;font-weight:bold;color:${thC(th,'text_dark')};visibility:${s};">${lc.heading||''}</span>
        </div>
        <div style="font-size:14px;color:${thC(th,'text_body')};line-height:1.7;white-space:pre-wrap;visibility:${s};">${lc.content||''}</div>
      </div>
      <div style="position:absolute;left:760px;top:115px;right:40px;bottom:${bb?'110':'36'}px;display:flex;flex-direction:column;gap:14px;">
        ${rcs.map(rc => {
          const items = rc.items||[];
          return `<div class="card" style="flex:1;padding:20px;">
            <div style="font-size:16px;font-weight:bold;color:${thC(th,'text_dark')};margin-bottom:12px;visibility:${s};">${rc.heading||''}</div>
            <div style="display:flex;gap:16px;">
              ${items.map(it => `<div style="flex:1;">
                <div style="font-size:13px;font-weight:bold;color:${thC(th,'secondary')};margin-bottom:4px;visibility:${s};">${it.label||''}</div>
                <div style="font-size:12px;color:${thC(th,'text_body')};line-height:1.6;visibility:${s};">${it.text||''}</div>
              </div>`).join('')}
            </div>
          </div>`;
        }).join('')}
      </div>
      ${bb?`<div style="position:absolute;left:40px;bottom:20px;right:40px;height:76px;background:${thC(th,'secondary')};border-radius:6px;padding:14px 24px;">
        <div style="font-size:15px;font-weight:bold;color:${thC(th,'primary')};visibility:${s};">${bb.heading||''}</div>
        <div style="font-size:12px;color:${thC(th,'primary')}cc;margin-top:4px;visibility:${s};">${bb.text||''}</div>
      </div>`:''}
      ${pageBadgeHtml(th, d.page, show)}
    </body></html>`;
  },
  texts(th, d) {
    const lc=d.left_card||{}, rcs=d.right_cards||[], bb=d.bottom_bar;
    const t = [
      T(65,28,1500,50, d.title||'', {fs:24, c:th.accent, ff:'Georgia', b:true}),
    ];
    if(d.subtitle) t.push(T(65,80,1500,24, d.subtitle, {fs:11, c:th.text_body}));
    // Left card texts
    t.push(T(80,120,80,35, lc.number||'01', {fs:15, c:th.primary, b:true, a:'center'}));
    t.push(T(170,120,500,35, lc.heading||'', {fs:15, c:th.text_dark, b:true}));
    t.push(T(65,175,650,600, (lc.content||'').replace(/\\n/g,'\n'), {fs:11, c:th.text_body, va:'top'}));
    // Right cards
    let rcY = 120;
    const bbH = bb ? 110 : 36;
    const rcTotalH = H - 115 - bbH;
    const rcH = rcs.length>0 ? (rcTotalH - (rcs.length-1)*14) / rcs.length : rcTotalH;
    rcs.forEach((rc,i) => {
      const ry = 115 + i*(rcH+14);
      t.push(T(785, ry+20, 800, 24, rc.heading||'', {fs:13, c:th.text_dark, b:true}));
      (rc.items||[]).forEach((it,j) => {
        const ix = 785 + j * 520;
        t.push(T(ix, ry+50, 490, 20, it.label||'', {fs:10, c:th.secondary, b:true}));
        t.push(T(ix, ry+74, 490, rcH-100, it.text||'', {fs:10, c:th.text_body, va:'top'}));
      });
    });
    // Bottom bar
    if(bb) {
      t.push(T(65, H-92, 800, 24, bb.heading||'', {fs:12, c:th.primary, b:true}));
      t.push(T(65, H-68, 1700, 22, bb.text||'', {fs:10, c:th.primary}));
    }
    return t;
  }
};

// ── 6. structured_content ──
TEMPLATES.structured_content = {
  html(th, d, show) {
    const s = vis(show);
    const secs = d.sections||[];
    const bb = d.bottom_bar;
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Calibri,Arial,sans-serif; }
    </style></head><body>
      <div style="position:absolute;left:40px;top:28px;display:flex;align-items:center;gap:16px;">
        <div style="width:5px;height:44px;background:${thC(th,'secondary')};border-radius:2px;"></div>
        <span style="font-size:30px;font-weight:bold;color:${thC(th,'accent')};font-family:Georgia,serif;visibility:${s};">${d.title||''}</span>
      </div>
      ${d.subtitle?`<div style="position:absolute;left:65px;top:80px;font-size:14px;color:${thC(th,'text_body')};visibility:${s};">${d.subtitle}</div>`:''}
      <div style="position:absolute;left:40px;top:110px;right:40px;bottom:${bb?'105':'30'}px;border:1px solid ${thC(th,'secondary')}44;border-radius:8px;overflow:hidden;">
        <div style="display:flex;align-items:center;gap:12px;padding:18px 24px;border-bottom:1px solid ${thC(th,'secondary')}22;">
          <div style="background:${thC(th,'secondary')};color:${thC(th,'primary')};font-size:16px;font-weight:bold;padding:5px 13px;border-radius:4px;visibility:${s};">${d.number_badge||'01'}</div>
          <span style="font-size:18px;font-weight:bold;color:${thC(th,'accent')};visibility:${s};">${d.heading||''}</span>
        </div>
        ${secs.map((sec,i) => `
          ${i>0?`<div style="margin:0 24px;border-top:1px dashed ${thC(th,'secondary')}33;"></div>`:''}
          <div style="padding:14px 24px;">
            <div style="font-size:15px;font-weight:bold;color:${thC(th,'accent')};margin-bottom:4px;visibility:${s};">${sec.heading||''}</div>
            <div style="font-size:13px;color:${thC(th,'text_body')};line-height:1.6;visibility:${s};">${sec.text||''}</div>
          </div>
        `).join('')}
        ${d.callout?`<div style="margin:8px 24px;padding:10px 20px;background:${thC(th,'bg_light')};border-radius:6px;border:1px solid ${thC(th,'secondary')}22;text-align:center;font-size:13px;color:${thC(th,'text_dark')};visibility:${s};">${d.callout.text||''}</div>`:''}
      </div>
      ${bb?`<div style="position:absolute;left:40px;bottom:18px;right:40px;height:70px;background:${thC(th,'secondary')};border-radius:6px;padding:12px 24px;">
        <div style="font-size:14px;font-weight:bold;color:${thC(th,'primary')};visibility:${s};">${bb.heading?bb.heading+'：':''}${bb.text||''}</div>
      </div>`:''}
      ${pageBadgeHtml(th, d.page, show)}
    </body></html>`;
  },
  texts(th, d) {
    const secs=d.sections||[], bb=d.bottom_bar;
    const t = [
      T(65,28,1500,50, d.title||'', {fs:24, c:th.accent, ff:'Georgia', b:true}),
    ];
    if(d.subtitle) t.push(T(65,80,1500,24, d.subtitle, {fs:11, c:th.text_body}));
    t.push(T(85,118,80,30, d.number_badge||'01', {fs:13, c:th.primary, b:true, a:'center'}));
    t.push(T(175,118,1500,30, d.heading||'', {fs:15, c:th.accent, b:true}));
    const cardTop=165, cardBot=bb?975:H-30;
    const secH = (cardBot-cardTop-60) / Math.max(secs.length,1);
    secs.forEach((sec,i) => {
      const sy = cardTop + i*secH;
      t.push(T(65,sy+5,1700,24, sec.heading||'', {fs:12, c:th.accent, b:true}));
      t.push(T(65,sy+30,1700,secH-40, sec.text||'', {fs:10, c:th.text_body, va:'top'}));
    });
    if(d.callout) t.push(T(100,cardBot-45,1700,30, d.callout.text||'', {fs:10, c:th.text_dark, a:'center'}));
    if(bb) t.push(T(65,H-82,1700,30, (bb.heading?bb.heading+'：':'')+(bb.text||''), {fs:11, c:th.primary, b:true}));
    return t;
  }
};

// ── 7. big_statement ──
TEMPLATES.big_statement = {
  html(th, d, show) {
    const s = vis(show);
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Georgia,serif; }
    </style></head><body>
      <div style="position:absolute;right:-80px;top:-80px;width:500px;height:500px;border-radius:50%;background:${thC(th,'secondary')}15;"></div>
      <div style="position:absolute;left:60px;top:60px;font-size:200px;color:${thC(th,'secondary')}18;font-weight:bold;line-height:1;">"</div>
      <div style="position:absolute;left:0;top:0;right:0;bottom:0;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:0 120px;text-align:center;">
        <div style="font-size:40px;font-weight:bold;color:${thC(th,'accent')};line-height:1.4;visibility:${s};">${(d.statement||'').replace(/\n/g,'<br>')}</div>
        ${d.attribution?`<div style="margin-top:30px;font-size:18px;color:${thC(th,'secondary')};visibility:${s};">— ${d.attribution}</div>`:''}
      </div>
    </body></html>`;
  },
  texts(th, d) {
    const t = [T(120,300,1680,350, (d.statement||'').replace(/\n/g,'\n'), {fs:32, c:th.accent, ff:'Georgia', b:true, a:'center'})];
    if(d.attribution) t.push(T(120,680,1680,35, '— '+(d.attribution||''), {fs:14, c:th.secondary, a:'center'}));
    return t;
  }
};

// ── 8. end ──
TEMPLATES.end = {
  html(th, d, show) {
    const s = vis(show);
    return `<html><head><meta charset="utf-8"><style>${RESET}
      body { background:${thC(th,'primary')}; font-family:Georgia,serif; }
    </style></head><body>
      <div style="position:absolute;left:-100px;top:-100px;width:350px;height:350px;border-radius:50%;background:${thC(th,'secondary')}1a;"></div>
      <div style="position:absolute;right:-50px;bottom:-50px;width:400px;height:280px;background:${thC(th,'secondary')}22;border-radius:12px;"></div>
      <div style="position:absolute;left:0;top:0;right:0;bottom:0;display:flex;flex-direction:column;align-items:center;justify-content:center;">
        <div style="font-size:52px;font-weight:bold;color:${thC(th,'accent')};visibility:${s};">${(d.title||'').replace(/\n/g,'<br>')}</div>
        ${d.subtitle?`<div style="margin-top:24px;font-size:24px;color:${thC(th,'secondary')};visibility:${s};">${d.subtitle}</div>`:''}
        ${d.contact?`<div style="margin-top:50px;font-size:16px;color:${thC(th,'secondary')}aa;visibility:${s};">${d.contact}</div>`:''}
      </div>
    </body></html>`;
  },
  texts(th, d) {
    const t = [T(100,300,1720,200, (d.title||'').replace(/\n/g,'\n'), {fs:42, c:th.accent, ff:'Georgia', b:true, a:'center'})];
    if(d.subtitle) t.push(T(100,530,1720,40, d.subtitle, {fs:19, c:th.secondary, a:'center'}));
    if(d.contact) t.push(T(100,620,1720,30, d.contact, {fs:13, c:th.secondary, a:'center'}));
    return t;
  }
};

// ── Aliases for backward compat ──
TEMPLATES.cover = TEMPLATES.cover_pro;

// ══════════════════════════════════════════════════════════
// MAIN
// ══════════════════════════════════════════════════════════
async function main() {
  const args = process.argv.slice(2);
  if (args.length < 1) { console.error("Usage: node html2pptx.js <input.json> [output.pptx]"); process.exit(1); }

  const plan = JSON.parse(fs.readFileSync(args[0], "utf-8"));
  const outputPath = args[1] || "output.pptx";
  const th = plan.theme;
  const slides = plan.slides || [];

  if (!th) { console.error("Error: missing 'theme'."); process.exit(1); }

  const tmpDir = path.join("/tmp", "html2pptx_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });

  console.log("Launching browser...");
  const browser = await puppeteer.launch({
    headless: "new",
    executablePath: "/opt/pw-browsers/chromium-1194/chrome-linux/chrome",
    args: ['--no-sandbox','--disable-setuid-sandbox','--disable-dev-shm-usage','--disable-gpu']
  });

  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "HTML-PPT Skill";
  pres.title = slides[0]?.title || "Presentation";

  for (let i = 0; i < slides.length; i++) {
    const sd = slides[i];
    const tpl = TEMPLATES[sd.template];
    if (!tpl) { console.warn(`Unknown template "${sd.template}" (page ${sd.page}), skipping.`); continue; }

    console.log(`  Slide ${i+1}/${slides.length}: ${sd.template}`);

    // Render background (text hidden)
    const bgHtml = tpl.html(th, sd, false);
    const bgPath = path.join(tmpDir, `bg_${i}.png`);
    const page = await browser.newPage();
    await page.setViewport({ width: W, height: H });
    await page.setContent(bgHtml, { waitUntil: 'domcontentloaded', timeout: 10000 });
    await page.screenshot({ path: bgPath, type: 'png' });
    await page.close();

    // Create pptx slide
    const slide = pres.addSlide();
    const bgData = fs.readFileSync(bgPath);
    slide.background = { data: "image/png;base64," + bgData.toString("base64") };

    // Add text overlays
    const texts = tpl.texts(th, sd);
    for (const t of texts) {
      slide.addText(t.text, {
        x: px(t.x, 'x'), y: px(t.y, 'y'), w: px(t.w, 'x'), h: px(t.h, 'y'),
        fontSize: Math.round(t.fontSize * 0.75),
        fontFace: (t.fontFace||'Calibri').split(',')[0].trim(),
        color: (t.color||'FFFFFF').replace('#',''),
        bold: t.bold, align: t.align, valign: t.valign, margin: 0,
        italic: t.italic || false
      });
    }
  }

  await browser.close();

  // Cleanup
  fs.rmSync(tmpDir, { recursive: true, force: true });

  await pres.writeFile({ fileName: outputPath });
  console.log(`\nDone: ${outputPath} (${slides.length} slides)`);
}

main().catch(err => { console.error("Error:", err.message || err); process.exit(1); });
