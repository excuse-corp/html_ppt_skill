# Common Pitfalls — PptxGenJS

Read this BEFORE writing any pptxgenjs code. These issues cause file corruption, visual bugs, or broken output.

---

## Critical — File Corruption

### 1. NEVER use "#" with hex colors
```javascript
color: "FF0000"      // ✅ CORRECT
color: "#FF0000"     // ❌ CORRUPTS FILE
```

### 2. NEVER encode opacity in hex color strings
8-char colors corrupt the file. Use the `opacity` property instead.
```javascript
shadow: { color: "00000020" }                    // ❌ CORRUPTS FILE
shadow: { color: "000000", opacity: 0.12 }       // ✅ CORRECT
```

### 3. NEVER use negative shadow offset
```javascript
shadow: { offset: -2 }    // ❌ CORRUPTS FILE
shadow: { offset: 2, angle: 270 }  // ✅ Use angle to control direction
```

---

## Critical — Silent Bugs

### 4. NEVER reuse option objects across calls
PptxGenJS mutates objects in-place (converting values to EMU). The second call gets corrupted values.
```javascript
// ❌ WRONG — shared object gets mutated
const shadow = { type: "outer", blur: 6, offset: 2, color: "000000", opacity: 0.15 };
slide.addShape(pres.shapes.RECTANGLE, { shadow, ... });
slide.addShape(pres.shapes.RECTANGLE, { shadow, ... });

// ✅ CORRECT — factory function creates fresh object each time
const makeShadow = () => ({ type: "outer", blur: 6, offset: 2, color: "000000", opacity: 0.15 });
slide.addShape(pres.shapes.RECTANGLE, { shadow: makeShadow(), ... });
slide.addShape(pres.shapes.RECTANGLE, { shadow: makeShadow(), ... });
```

### 5. NEVER use unicode bullets
```javascript
slide.addText("• First item", { ... });  // ❌ Creates double bullets
{ text: "First item", options: { bullet: true } }  // ✅ CORRECT
```

### 6. NEVER use lineSpacing with bullets
Causes excessive gaps. Use `paraSpaceAfter` instead.

### 7. NEVER use ROUNDED_RECTANGLE with accent border overlays
The rectangular overlay won't cover rounded corners.
```javascript
// ❌ Accent bar doesn't align with rounded corners
slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { ... });
slide.addShape(pres.shapes.RECTANGLE, { x: sameX, y: sameY, w: 0.06, h: sameH, ... });

// ✅ Use RECTANGLE for cards that need accent side bars
slide.addShape(pres.shapes.RECTANGLE, { ... });
slide.addShape(pres.shapes.RECTANGLE, { x: sameX, y: sameY, w: 0.06, h: sameH, ... });
```

### 8. charSpacing not letterSpacing
`letterSpacing` is silently ignored. Use `charSpacing` for character spacing.

---

## Critical — Contrast & Visibility (THE MOST COMMON VISUAL FAILURE)

### 9. NEVER use high transparency on cards over dark backgrounds
This is the #1 cause of "invisible text" bugs. When a card has `transparency: 80+` over a dark background, the card becomes nearly the same color as the background. Text placed inside appears to vanish.

```javascript
// ❌ WRONG — transparent white card on dark bg = invisible text
slide.addShape(pres.shapes.RECTANGLE, {
  fill: { color: "FFFFFF" }, transparency: 88,  // card looks dark blue, same as bg
  ...
});
slide.addText("content", { color: "FFFFFF" });  // white on near-dark = invisible

// ✅ CORRECT — solid WHITE card with dark text (maximum contrast on dark slides)
slide.addShape(pres.shapes.RECTANGLE, {
  fill: { color: "FFFFFF" },  // solid white = clearly visible against any dark bg
  ...
});
slide.addText("content", { color: "0052CC" });  // dark blue on white = readable
```

### 10. NEVER use same-family colors for card and slide background (THE BLENDING TRAP)

This is the #2 most common failure: using a medium-blue card (`1A4FAA`, `1A5FCC`, `2255BB`) on a dark-blue background (`0052CC`). To the designer's eye at close range on a bright monitor, these look different. But in a real presentation from 3 meters away, or rendered in a PDF/screenshot, the delta is too small — cards become invisible.

**The test: squint at the slide. Can you still see card boundaries?** If not, the color delta is too small.

```javascript
// ❌ WRONG — card barely visible against dark bg (3B7DD8 and 0052CC are same family)
slide.addShape(pres.shapes.RECTANGLE, { fill: { color: "1A4FAA" } });  // on 0052CC bg = blends in

// ✅ CORRECT — WHITE card on dark bg (maximum clarity at distance)
slide.addShape(pres.shapes.RECTANGLE, { fill: { color: "FFFFFF" } });
slide.addText("content", { color: "333333" });  // dark grey on white = perfect

// ✅ CORRECT ALTERNATIVE — if you must use a dark card, add a bright border
slide.addShape(pres.shapes.RECTANGLE, {
  fill: { color: "1A4FAA" },
  line: { color: "CCE0FF", width: 2 }  // light border creates boundary
});
slide.addText("content", { color: "FFFFFF" });
```

**Rule of thumb for dark background slides — card hierarchy:**

| Priority | Card Style | Card Fill | Text Color | When to Use |
|----------|-----------|-----------|------------|-------------|
| **Best** | White card | `FFFFFF` | `0052CC` or `333333` | Always preferred on dark slides |
| Good | Light tint | `E8F0FF` | `0033A0` | When white feels too stark |
| Acceptable | Dark card + bright border | `1A4FAA` + `CCE0FF` border 2px | `FFFFFF` | When consistent dark theme required |
| **Never** | Same-family card | `1A5FCC`, `2255BB` | any | Always blends into background |

### 11. NEVER use secondary color for text on dark backgrounds
`secondary` (`3B7DD8`) on `primary` (`0052CC`) background = near-invisible. Always use `FFFFFF` (accent) for text on dark slides.

```javascript
// ❌ Nearly invisible — blue on blue
s.addText('副标题文字', { color: theme.secondary });  // 3B7DD8 on 0052CC bg

// ✅ Clearly readable
s.addText('副标题文字', { color: 'FFFFFF' });  // or use a lighter tint: 'CCE0FF'
```

### 12. Safe color pairings reference

| Element | Background | Text Color | Card Border |
|---------|-----------|------------|-------------|
| Main title | `primary` (0052CC) | `FFFFFF` | — |
| Subtitle / tagline | `primary` (0052CC) | `FFFFFF` or `CCE0FF` | — |
| Card on dark slide | `FFFFFF` (white) | `0052CC` or `333333` | optional `D0E4FF` |
| Card on dark slide (alt) | `1A4FAA` | `FFFFFF` | `CCE0FF` 2px required |
| Card header strip | `3B7DD8` | `FFFFFF` or `0052CC` | — |
| Bottom bar on dark slide | `3B7DD8` | `0052CC` bold | — |
| Card on light slide | `EEF4FF` | `333333` | `C8D8F8` 1px |

---

## Visual — Common Mistakes

### 12. Text overflows container
Always set text container `h` large enough. Chinese text is wider than English at same font size. Test with actual content length.

### 13. Forgetting `margin: 0` on text boxes
Text boxes have default internal padding. Set `margin: 0` when aligning text precisely with shapes or icons.

### 14. Missing `breakLine: true` in text arrays
Without this, multiple text items render on the same line.
```javascript
slide.addText([
  { text: "Line 1", options: { breakLine: true } },
  { text: "Line 2", options: { breakLine: true } },
  { text: "Line 3" }  // Last item doesn't need breakLine
], { ... });
```

### 15. Each presentation needs a fresh pptxgen() instance
Never reuse a `pptxgen()` object across presentations.

---

## Design — Frequent Issues

### 16. All slides look the same
Vary templates. Use the template distribution guide in `templates.md`. Never repeat the same layout 3+ times in a row.

### 17. Text-only slides
Every slide needs geometric visual elements — color blocks, accent bars, background shapes. A slide with only text elements looks like a Word document.

### 18. Missing page number badges
All slides except Cover and End MUST have a page number badge.

### 19. Centered everything
Avoid centering all content. Use asymmetric layouts (40/60 splits, left-anchored titles with offset content). Symmetry feels static; asymmetry feels designed.

---

## QA Process

### Step 1: Generate & Rasterize
```bash
node gen_ppt.js
python /mnt/skills/public/pptx/scripts/office/soffice.py --headless --convert-to pdf output.pptx
rm -f slide-*.jpg
pdftoppm -jpeg -r 150 output.pdf slide
ls -1 "$PWD"/slide-*.jpg
```

### Step 2: Per-Slide QA Agent Loop
See `SKILL.md` Phase 5 for the full QA Sub-Agent invocation pattern.

For each slide image, check:
- **Contrast** (CRITICAL): All text immediately readable against its background
- **Content visibility**: No clipped text, no missing bullet content
- **Layout & density**: No large empty zones, no overflow
- **Visual design**: Decorative elements present, clear hierarchy
- **Color consistency**: Colors match theme palette
- **Page badge**: Visible on all non-cover/end slides

### Step 3: Fix and Re-verify
Apply targeted fixes to the specific slide code block. Re-rasterize and re-check.
One fix often creates another problem — always re-run QA after every fix.
Maximum 3 iterations per slide.
