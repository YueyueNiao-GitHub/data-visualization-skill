# Style Presets Reference

Source: [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides) — MIT License

Use these presets when generating HTML dashboards or reports. Pick based on context:

| Use Case | Recommended Theme |
|---|---|
| Business report / KPI dashboard | Electric Studio |
| Executive presentation | Bold Signal |
| Internal tool / developer data | Terminal Green |
| HR / culture report | Notebook Tabs |
| Product launch / innovation | Creative Voltage |
| Clean minimal analysis | Swiss Modern |

## ANTI-SLOP RULES (MANDATORY)

- **NEVER** use Inter, Roboto, Arial as display fonts
- **NEVER** use `#6366f1` (generic indigo) or purple gradients on white
- **NEVER** center everything with equal padding
- **ALWAYS** use `clamp()` for font sizes — never fixed px/rem
- **ALWAYS** negate CSS functions with `calc(-1 * clamp(...))` — never `-clamp(...)`
- **ALWAYS** use CSS variables for consistency

---

## Dark Themes

### 1. Bold Signal
**Vibe:** Confident, bold, modern, high-impact
**Best for:** Executive dashboards, KPI reports, confident data stories

**Layout:** Colored card on dark gradient. Section numbers top-left.

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Archivo+Black&family=Space+Grotesk:wght@400;500&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-primary: #1a1a1a;
    --bg-gradient: linear-gradient(135deg, #1a1a1a 0%, #2d2d2d 50%, #1a1a1a 100%);
    --card-bg: #FF5722;
    --text-primary: #ffffff;
    --text-secondary: rgba(255,255,255,0.6);
    --text-on-card: #1a1a1a;
    --font-display: 'Archivo Black', sans-serif;
    --font-body: 'Space Grotesk', sans-serif;
}
```

**Signature:**
- Bold colored card (orange/coral) as focal point
- Large section numbers (01, 02…)
- Grid-based layout

---

### 2. Electric Studio
**Vibe:** Clean, professional, high contrast
**Best for:** Business reports, corporate dashboards, HR data

**Layout:** Split panel — content area + accent panel. Brand marks in corners.

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;800&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-dark: #0a0a0a;
    --bg-white: #ffffff;
    --accent-blue: #4361ee;
    --text-dark: #0a0a0a;
    --text-light: #ffffff;
    --text-secondary: rgba(255,255,255,0.65);
    --font-display: 'Manrope', sans-serif;
    --font-body: 'Manrope', sans-serif;
}
```

**Signature:**
- Two-panel vertical split (dark sidebar + white content)
- Accent bar on panel edge
- Minimal, confident spacing

---

### 3. Creative Voltage
**Vibe:** Energetic, retro-modern
**Best for:** Innovation reports, product metrics, tech dashboards

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@700;800&family=Space+Mono:wght@400;700&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-primary: #0066ff;
    --bg-dark: #1a1a2e;
    --accent-neon: #d4ff00;
    --text-light: #ffffff;
    --text-dim: rgba(255,255,255,0.7);
    --font-display: 'Syne', sans-serif;
    --font-mono: 'Space Mono', monospace;
}
```

**Signature:** Electric blue + neon yellow, halftone patterns, bold typography

---

### 4. Dark Botanical
**Vibe:** Elegant, sophisticated, premium
**Best for:** Annual reports, premium data stories, culture metrics

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Cormorant:ital,wght@0,400;0,600;1,400&family=IBM+Plex+Sans:wght@300;400&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-primary: #0f0f0f;
    --text-primary: #e8e4df;
    --text-secondary: #9a9590;
    --accent-warm: #d4a574;
    --accent-pink: #e8b4b8;
    --accent-gold: #c9b896;
    --font-display: 'Cormorant', serif;
    --font-body: 'IBM Plex Sans', sans-serif;
}
```

**Signature:** Abstract blurred gradient circles, warm accents, serif typography

---

## Light Themes

### 5. Notebook Tabs
**Vibe:** Editorial, organized, tactile
**Best for:** Structured reports, multi-section analysis, HR documents

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Bodoni+Moda:wght@400;700&family=DM+Sans:wght@400;500&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-outer: #2d2d2d;
    --bg-page: #f8f6f1;
    --text-primary: #1a1a1a;
    --text-secondary: #666;
    --tab-1: #98d4bb;  /* Mint */
    --tab-2: #c7b8ea;  /* Lavender */
    --tab-3: #f4b8c5;  /* Pink */
    --tab-4: #a8d8ea;  /* Sky */
    --tab-5: #ffe6a7;  /* Cream */
    --font-display: 'Bodoni Moda', serif;
    --font-body: 'DM Sans', sans-serif;
}
```

**Signature:** Cream paper card, colorful tabs on right edge (vertical text), binder holes left

---

### 6. Pastel Geometry
**Vibe:** Friendly, modern, approachable
**Best for:** Team metrics, survey results, friendly dashboards

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;700;800&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-primary: #c8d9e6;
    --card-bg: #faf9f7;
    --pill-pink: #f0b4d4;
    --pill-mint: #a8d4c4;
    --pill-sage: #5a7c6a;
    --pill-lavender: #9b8dc4;
    --pill-violet: #7c6aad;
    --text-dark: #1a1a1a;
    --font-display: 'Plus Jakarta Sans', sans-serif;
    --font-body: 'Plus Jakarta Sans', sans-serif;
}
```

---

### 7. Split Pastel
**Vibe:** Playful, modern, creative
**Best for:** Fun metrics, team dashboards, informal reports

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;700;800&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-peach: #f5e6dc;
    --bg-lavender: #e4dff0;
    --text-dark: #1a1a1a;
    --badge-mint: #c8f0d8;
    --badge-yellow: #f0f0c8;
    --badge-pink: #f0d4e0;
    --font-display: 'Outfit', sans-serif;
    --font-body: 'Outfit', sans-serif;
}
```

---

### 8. Vintage Editorial
**Vibe:** Witty, editorial, personality-driven
**Best for:** Narrative reports, storytelling dashboards, unique data stories

**Fonts:**
```html
<link href="https://fonts.googleapis.com/css2?family=Fraunces:wght@700;900&family=Work+Sans:wght@400;500&display=swap" rel="stylesheet">
```

**CSS Variables:**
```css
:root {
    --bg-cream: #f5f3ee;
    --text-primary: #1a1a1a;
    --text-secondary: #555;
    --accent-warm: #e8d4c0;
    --font-display: 'Fraunces', serif;
    --font-body: 'Work Sans', sans-serif;
}
```

---

## Specialty Themes

### 9. Neon Cyber
**Vibe:** Futuristic, techy
**Colors:** `#0a0f1c` bg, `#00ffcc` cyan, `#ff00aa` magenta
**Fonts:** Clash Display + Satoshi (Fontshare CDN)
**Signature:** Particle backgrounds, neon glow, grid lines

```css
:root {
    --bg-primary: #0a0f1c;
    --accent-cyan: #00ffcc;
    --accent-magenta: #ff00aa;
    --text-primary: #e0f7ff;
}
```

---

### 10. Terminal Green
**Vibe:** Developer, hacker aesthetic
**Colors:** `#0d1117` bg (GitHub dark), `#39d353` green
**Fonts:** JetBrains Mono only
**Signature:** Scan lines, blinking cursor, monospace everything

```css
:root {
    --bg-primary: #0d1117;
    --accent-green: #39d353;
    --text-primary: #c9d1d9;
    --text-dim: #6e7681;
}
```

---

### 11. Swiss Modern
**Vibe:** Minimal, Bauhaus-inspired
**Colors:** Pure white, pure black, `#ff3300` red
**Fonts:** Archivo (800) + Nunito (400)
**Signature:** Visible grid, asymmetric layout, geometric accents

```css
:root {
    --bg-primary: #ffffff;
    --text-primary: #000000;
    --accent-red: #ff3300;
}
```

---

### 12. Paper & Ink
**Vibe:** Literary, editorial, thoughtful
**Colors:** Warm cream `#faf9f7`, charcoal `#1a1a1a`, crimson `#c41e3a`
**Fonts:** Cormorant Garamond + Source Serif 4
**Signature:** Drop caps, pull quotes, elegant horizontal rules

```css
:root {
    --bg-primary: #faf9f7;
    --text-primary: #1a1a1a;
    --accent-crimson: #c41e3a;
}
```

---

## Responsive HTML Dashboard Base

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard</title>
<!-- Theme font (replace with chosen theme font link) -->
<link href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;800&display=swap" rel="stylesheet">
<style>
/* === MANDATORY BASE (from frontend-slides viewport-base.css) === */
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
html { font-size: clamp(14px, 1.5vw, 18px); }

/* All text uses clamp() - NEVER fixed px/rem */
h1 { font-size: clamp(1.8rem, 4vw, 3.5rem); }
h2 { font-size: clamp(1.4rem, 2.5vw, 2.2rem); }
h3 { font-size: clamp(1.1rem, 1.8vw, 1.6rem); }
p  { font-size: clamp(0.85rem, 1.2vw, 1.1rem); }

/* Negating clamp: ALWAYS use calc(-1 * clamp()) */
/* right: calc(-1 * clamp(28px, 3.5vw, 44px));  ← CORRECT */
/* right: -clamp(28px, 3.5vw, 44px);            ← WRONG (silently ignored) */

@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after { animation-duration: 0.01ms !important; transition-duration: 0.01ms !important; }
}
</style>
</head>
<body>
<!-- Apply chosen theme CSS variables -->
</body>
</html>
```
