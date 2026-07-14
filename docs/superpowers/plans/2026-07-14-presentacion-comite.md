# Presentación Comité Ejecutivo — Julio 2026 — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a single self-contained `index.html` that presents the content of `presentación/WAM_Innovation_Comite_Julio2026.pptx` as a 9-slide web presentation using WAM Innovation's established visual identity (dark background, single pink accent, TiemposFine/Inter typography), with a video-background cover slide.

**Architecture:** One static HTML file with inline `<style>` and `<script>` — no build step, no bundler, no package manager. A GSAP-driven slide engine (copied from the validated `ejemplos/ejemplo-contenido.html` pattern) handles transitions, keyboard/touch/dots navigation, and scale-to-fit. Each of the 9 slides is a fixed `<div class="slide">` inside a 1440×900 stage that CSS `transform:scale()` fits to the viewport.

**Tech Stack:** Plain HTML5, CSS3 (custom properties, grid, flexbox), vanilla JS, GSAP 3.12.5 via CDN (`https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/gsap.min.js`). Self-hosted `.woff2` fonts already in `fonts/`. Video already in project root: `vídeo-portada.mp4` (filename contains an accented í — copy it verbatim in `src` attributes, do not rename the file).

**Note on verification approach:** this project has no test framework (it's a static single-page deck, not an application with business logic to unit-test). Each task's "test" steps are therefore: (1) a deterministic `grep` check confirming the expected markup/CSS landed in `index.html` at the right place, and (2) a manual browser check with an explicit, itemized checklist of what to look at — this is the practical equivalent of a passing test for static visual content. Serve the file locally instead of double-clicking it, so relative asset loading (fonts, video) behaves like it will in the real deck:

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && python3 -m http.server 8000
```

Then open `http://localhost:8000/index.html`. Keep this server running across all tasks.

## Global Constraints

- Single file `index.html` at the project root. No build step, no external dependencies beyond GSAP CDN, the local fonts, and the local video.
- Exactly **9 slides total**, numbered `01/09` through `09/09` — this matches the 9 slides of the source pptx 1:1 (the cover *is* slide 1, not an addition on top of 9).
- **Single accent color only:** `#FF7EFF` (pink/magenta). Do not introduce the secondary blue/green accents that `ejemplo-contenido.html` used for its three-agent color-coding — this project has no such use case and the client explicitly asked for one accent only.
- Background `#080808`, text `#ffffff`, title font `TiemposFine` (serif, used for headings/big numbers/italic emphasis), body font `Inter` (sans-serif).
- No slide de cierre adicional beyond the pptx's own slide 9 ("Lo que viene") — the deck ends there, per explicit client decision.
- No real screenshots/images anywhere — the source pptx has none embedded; every visual element (browser mockup, cards, icons) is built with HTML/CSS only.
- The Pulse video (slide 8) links externally to `https://www.youtube.com/watch?v=MKBM9_MWzcA` in a new tab — it is not embedded, since no local Pulse video file exists in the project.
- Content text must match the pptx verbatim (already extracted and verified against the source XML) — do not paraphrase or shorten it.

---

### Task 1: Base scaffold — document shell, design tokens, slide engine, shared components

**Files:**
- Create: `index.html`

**Interfaces:**
- Produces: the full page shell with 9 empty `.slide` containers (`#slide-01` … `#slide-09`), each containing a single placeholder comment (`<!-- SLIDE-0N-CONTENT -->`) that Tasks 2–10 will replace with real markup. Produces the shared CSS classes every later task relies on: `.section-tag`, `.slide-title`, `.slide-footer` / `.slide-num` / `.nav-hint` / `.nav-key`, `.content-top`, `.content-body`, `.content-body-centered`, `.slide-intro`, `.card` / `.card-eyebrow` / `.card-title` / `.card-body`, `.cards-2`, `.accent-line`, `.setup-steps` / `.setup-step` / `.step-num` / `.step-content-title` / `.step-content-body`, `.wam-logo` / `.wam-bar` / `.wam-wordmark`, `#progress` / `.dot`. Produces the JS slide engine: `TOTAL_SLIDES = 9`, `goToSlide(targetIndex, direction)`, `goNext()`, `goPrev()`, `buildProgress()`, `updateProgress()`, `scalePresentation()`, `init()`.

- [ ] **Step 1: Write `index.html` with the full shell**

```html
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>WAM Innovation — Comité Ejecutivo, Julio 2026</title>
<style>
  /* === FONTS === */
  @font-face { font-family:'TiemposFine'; src:url('fonts/TiemposFine-Regular.woff2') format('woff2'); font-weight:400; font-style:normal; font-display:swap; }
  @font-face { font-family:'TiemposFine'; src:url('fonts/TiemposFine-Italic.woff2') format('woff2'); font-weight:400; font-style:italic; font-display:swap; }
  @font-face { font-family:'Inter'; src:url('fonts/Inter-Regular.woff2') format('woff2'); font-weight:400; font-style:normal; font-display:swap; }
  @font-face { font-family:'Inter'; src:url('fonts/Inter-Medium.woff2') format('woff2'); font-weight:500; font-style:normal; font-display:swap; }

  /* === VARIABLES === */
  :root {
    --bg: #080808;
    --text: #ffffff;
    --text-muted: #555555;
    --accent: #FF7EFF;
    --surface: rgba(255,255,255,0.03);
    --surface-border: rgba(255,255,255,0.07);
    --font-title: 'TiemposFine', Georgia, serif;
    --font-body: 'Inter', system-ui, -apple-system, sans-serif;
    --slide-pad-x: 72px;
    --slide-pad-y: 52px;
  }

  /* === RESET === */
  *, *::before, *::after { margin:0; padding:0; box-sizing:border-box; }
  html, body {
    width:100%; height:100%; overflow:hidden;
    background:var(--bg); color:var(--text); font-family:var(--font-body);
    -webkit-font-smoothing:antialiased;
  }

  /* === SLIDE ENGINE === */
  #presentation { position:relative; width:100vw; height:100vh; overflow:hidden; }
  .slide {
    position:absolute; top:0; left:0; width:100%; height:100%;
    display:flex; flex-direction:column; justify-content:space-between; gap:24px;
    padding:var(--slide-pad-y) var(--slide-pad-x);
    opacity:0; pointer-events:none; will-change:transform, opacity;
  }
  .slide.is-active { pointer-events:auto; }

  /* === PROGRESS === */
  #progress { position:fixed; bottom:28px; left:50%; transform:translateX(-50%); display:flex; gap:7px; align-items:center; z-index:200; }
  .dot { border-radius:50%; background:#222; transition:width .3s,height .3s,background .3s,box-shadow .3s; cursor:pointer; width:6px; height:6px; }
  .dot.is-active { width:8px; height:8px; background:var(--accent); box-shadow:0 0 8px rgba(255,126,255,.6); }

  /* === WAM LOGO === */
  .wam-logo { display:flex; align-items:center; gap:10px; }
  .wam-bar { width:4px; height:24px; background:var(--accent); border-radius:2px; }
  .wam-wordmark { font-family:var(--font-body); font-weight:500; font-size:12px; letter-spacing:4px; }

  /* === SECTION TAG === */
  .section-tag { font-size:12px; font-weight:500; letter-spacing:3px; text-transform:uppercase; color:var(--accent); display:flex; align-items:center; gap:12px; }
  .section-tag::before { content:''; display:block; width:24px; height:2px; background:var(--accent); border-radius:1px; flex-shrink:0; }

  /* === SLIDE TITLE === */
  .slide-title { font-family:var(--font-title); font-size:clamp(30px,4.3vw,62px); font-weight:400; line-height:1.1; letter-spacing:-0.5px; color:var(--text); }
  .slide-title em { font-style:italic; color:var(--accent); }

  /* === SLIDE FOOTER === */
  .slide-footer { display:flex; align-items:center; justify-content:space-between; padding-bottom:8px; }
  .slide-num { font-size:11px; color:darkgrey; letter-spacing:1px; font-variant-numeric:tabular-nums; }
  .nav-hint { display:flex; align-items:center; gap:6px; }
  .nav-key { background:rgba(255,255,255,.04); border:1px solid rgba(255,255,255,.1); border-radius:4px; padding:2px 8px; font-size:10px; color:#333; cursor:pointer; user-select:none; transition:background .15s,color .15s; }
  .nav-key:hover { background:rgba(255,255,255,.10); color:var(--text); }

  /* === CONTENT WRAPPERS === */
  .content-top { display:flex; flex-direction:column; gap:20px; }
  .content-body { flex:1; min-height:0; overflow:hidden; display:flex; flex-direction:column; justify-content:center; gap:24px; }
  .content-body-centered { align-items:center; text-align:center; }
  .slide-intro { font-size:18px; color:darkgrey; line-height:1.6; max-width:760px; }

  /* === CARDS === */
  .card { background:var(--surface); border:1px solid var(--surface-border); border-radius:12px; padding:24px; transition:transform .2s ease,border-color .2s ease; cursor:default; display:flex; flex-direction:column; }
  .card:hover { transform:translateY(-3px); border-color:rgba(255,126,255,.3); }
  .card-eyebrow { font-size:12px; font-weight:500; letter-spacing:2px; text-transform:uppercase; color:var(--accent); margin-bottom:10px; }
  .card-title { font-size:19px; font-weight:500; color:var(--text); margin-bottom:8px; line-height:1.4; }
  .card-body { font-size:17px; color:darkgrey; line-height:1.65; }
  .cards-2 { display:grid; grid-template-columns:repeat(2,1fr); gap:18px; align-items:stretch; }

  /* === ACCENT LINE === */
  .accent-line { font-family:var(--font-title); font-style:italic; font-size:22px; color:var(--accent); border-left:2px solid var(--accent); padding-left:16px; line-height:1.4; }

  /* === SETUP STEPS === */
  .setup-steps { display:flex; flex-direction:column; gap:16px; }
  .setup-step { display:flex; align-items:flex-start; gap:20px; background:var(--surface); border:1px solid var(--surface-border); border-radius:12px; padding:20px 24px; transition:border-color .2s; }
  .setup-step:hover { border-color:rgba(255,126,255,.3); }
  .step-num { font-family:var(--font-title); font-style:italic; font-size:32px; color:var(--accent); line-height:1; flex-shrink:0; width:32px; }
  .step-content-title { font-size:19px; font-weight:500; color:var(--text); margin-bottom:6px; }
  .step-content-body { font-size:16px; color:darkgrey; line-height:1.6; }

  /* === RESPONSIVE === */
  @media (max-width:768px) {
    :root { --slide-pad-x:28px; --slide-pad-y:32px; }
    .cards-2 { grid-template-columns:1fr !important; gap:12px; }
    #progress { bottom:16px; }
  }
  @media (max-width:480px) {
    :root { --slide-pad-x:20px; --slide-pad-y:24px; }
    .nav-hint { display:none; }
  }
</style>
</head>
<body>
  <div id="presentation">
    <div class="slide" id="slide-01" style="padding:0;overflow:hidden;">
      <!-- SLIDE-01-CONTENT -->
    </div>
    <div class="slide" id="slide-02">
      <!-- SLIDE-02-CONTENT -->
    </div>
    <div class="slide" id="slide-03">
      <!-- SLIDE-03-CONTENT -->
    </div>
    <div class="slide" id="slide-04">
      <!-- SLIDE-04-CONTENT -->
    </div>
    <div class="slide" id="slide-05">
      <!-- SLIDE-05-CONTENT -->
    </div>
    <div class="slide" id="slide-06">
      <!-- SLIDE-06-CONTENT -->
    </div>
    <div class="slide" id="slide-07">
      <!-- SLIDE-07-CONTENT -->
    </div>
    <div class="slide" id="slide-08">
      <!-- SLIDE-08-CONTENT -->
    </div>
    <div class="slide" id="slide-09">
      <!-- SLIDE-09-CONTENT -->
    </div>
  </div>
  <div id="progress"></div>

  <script src="https://cdnjs.cloudflare.com/ajax/libs/gsap/3.12.5/gsap.min.js"></script>
  <script>
    const TOTAL_SLIDES = 9;
    let currentIndex = 0;
    let currentTl = null;

    const getSlides = () => document.querySelectorAll('.slide');
    const getDots = () => document.querySelectorAll('.dot');

    function updateProgress() {
      getDots().forEach((d, i) => d.classList.toggle('is-active', i === currentIndex));
    }

    function goToSlide(targetIndex, direction) {
      if (targetIndex < 0 || targetIndex >= TOTAL_SLIDES) return;
      if (targetIndex === currentIndex) return;

      if (currentTl) {
        currentTl.kill();
        currentTl = null;
        const slides = getSlides();
        slides.forEach((s, i) => {
          if (i === currentIndex) { gsap.set(s, { xPercent:0, opacity:1 }); s.classList.add('is-active'); }
          else { gsap.set(s, { xPercent:0, opacity:0 }); s.classList.remove('is-active'); }
        });
      }

      const slides = getSlides();
      const fromSlide = slides[currentIndex];
      const toSlide = slides[targetIndex];
      if (!fromSlide || !toSlide) return;

      const dir = direction !== undefined ? direction : (targetIndex > currentIndex ? 1 : -1);
      const toEls = toSlide.querySelectorAll('[data-a]');
      if (toEls.length) gsap.set(toEls, { opacity:0 });

      gsap.set(toSlide, { xPercent: dir * 100, opacity:1 });
      toSlide.classList.add('is-active');

      currentTl = gsap.timeline({
        onComplete: () => {
          fromSlide.classList.remove('is-active');
          gsap.set(fromSlide, { xPercent: -dir * 100, opacity:0 });
          currentIndex = targetIndex;
          currentTl = null;
          updateProgress();
        }
      });
      currentTl.to(fromSlide, { xPercent:-dir*100, duration:0.5, ease:'power2.inOut' }, 0);
      currentTl.to(toSlide,   { xPercent:0,          duration:0.5, ease:'power2.inOut' }, 0);
      if (toEls.length) {
        currentTl.to(toEls, { opacity:1, duration:0.4, stagger:0.1, ease:'power2.out', clearProps:'opacity' }, 0.15);
      }
      currentIndex = targetIndex;
      updateProgress();
    }

    const goNext = () => goToSlide(currentIndex + 1, 1);
    const goPrev = () => goToSlide(currentIndex - 1, -1);

    document.addEventListener('keydown', e => {
      if (['ArrowRight','ArrowDown',' '].includes(e.key)) { e.preventDefault(); goNext(); }
      if (['ArrowLeft','ArrowUp'].includes(e.key)) { e.preventDefault(); goPrev(); }
    });

    document.querySelectorAll('.nav-key').forEach(btn => {
      btn.addEventListener('click', e => {
        e.stopPropagation();
        if (btn.textContent.trim() === '←') goPrev(); else goNext();
      });
    });

    let touchStartX = 0, touchStartY = 0;
    document.addEventListener('touchstart', e => { touchStartX = e.changedTouches[0].clientX; touchStartY = e.changedTouches[0].clientY; }, { passive:true });
    document.addEventListener('touchend', e => {
      const dx = e.changedTouches[0].clientX - touchStartX;
      const dy = e.changedTouches[0].clientY - touchStartY;
      if (Math.abs(dx) > Math.abs(dy) && Math.abs(dx) > 40) dx < 0 ? goNext() : goPrev();
    }, { passive:true });

    function buildProgress() {
      const c = document.getElementById('progress');
      c.innerHTML = '';
      for (let i = 0; i < TOTAL_SLIDES; i++) {
        const dot = document.createElement('div');
        dot.className = 'dot' + (i === 0 ? ' is-active' : '');
        dot.addEventListener('click', () => goToSlide(i));
        c.appendChild(dot);
      }
    }

    const BASE_W = 1440, BASE_H = 900;
    function scalePresentation() {
      const scale = Math.min(window.innerWidth / BASE_W, window.innerHeight / BASE_H);
      const pres = document.getElementById('presentation');
      pres.style.width = BASE_W + 'px';
      pres.style.height = BASE_H + 'px';
      pres.style.transform = `scale(${scale})`;
      pres.style.transformOrigin = 'top left';
      pres.style.left = ((window.innerWidth - BASE_W * scale) / 2) + 'px';
      pres.style.top = ((window.innerHeight - BASE_H * scale) / 2) + 'px';
    }
    scalePresentation();
    window.addEventListener('resize', scalePresentation);

    function init() {
      buildProgress();
      const slides = getSlides();
      slides.forEach((s, i) => {
        if (i === 0) { s.classList.add('is-active'); gsap.set(s, { opacity:1, xPercent:0 }); }
        else { gsap.set(s, { opacity:0, xPercent:100 }); }
      });
      updateProgress();
      document.fonts.ready.then(() => {
        const els = slides[0] ? slides[0].querySelectorAll('[data-a]') : [];
        if (els.length) gsap.fromTo(els, { opacity:0 }, { opacity:1, duration:0.45, stagger:0.12, ease:'power2.out', clearProps:'opacity' });
      });
    }
    init();
  </script>
</body>
</html>
```

- [ ] **Step 2: Verify the shell structure**

Run:
```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'class="slide" id="slide-0' index.html
```
Expected: `9`

Run:
```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-0.-CONTENT' index.html
```
Expected: `9`

- [ ] **Step 3: Serve and visually verify in the browser**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && python3 -m http.server 8000
```
Open `http://localhost:8000/index.html`. Confirm:
- Page is a solid black (`#080808`) full-viewport rectangle — no scrollbars.
- 9 small dots appear centered at the bottom; the first one is pink/highlighted, the rest grey.
- Pressing the right arrow key does nothing visible yet (slides are empty) but does not throw a JS error — open the browser console and confirm it's clean.
- Clicking each of the 9 dots does not error in the console.

- [ ] **Step 4: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade el esqueleto base de la presentación: motor de slides, tokens y componentes compartidos

Contenedor de 9 slides vacíos con el motor GSAP (teclado, swipe, dots,
scale-to-fit) y la librería de componentes compartidos, listos para
rellenar slide a slide.
EOF
)"
```

---

### Task 2: Slide 1 — Portada con vídeo de fondo

**Files:**
- Modify: `index.html` (replace `<!-- SLIDE-01-CONTENT -->` and append CSS before `</style>`)

**Interfaces:**
- Consumes: `.wam-logo`/`.wam-bar`/`.wam-wordmark`, `.slide-footer`/`.slide-num` from Task 1.
- Produces: `.cover-video`, `.cover-overlay`, `.cover-eyebrow`, `.cover-title`, `.cover-copy`, `.cover-sub` — used only on this slide, no later task depends on them.

- [ ] **Step 1: Replace the slide-01 placeholder**

In `index.html`, replace:
```html
    <div class="slide" id="slide-01" style="padding:0;overflow:hidden;">
      <!-- SLIDE-01-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-01" style="padding:0;overflow:hidden;">
      <video class="cover-video" autoplay muted loop playsinline>
        <source src="vídeo-portada.mp4" type="video/mp4">
      </video>
      <div class="cover-overlay">
        <div class="wam-logo" data-a>
          <div class="wam-bar"></div>
          <div class="wam-wordmark">WAM</div>
        </div>
        <div class="cover-copy">
          <div class="cover-eyebrow" data-a>Comité Ejecutivo · Julio 2026</div>
          <div class="cover-title" data-a>Innovación, <em>a toda máquina</em></div>
          <div class="cover-sub" data-a>De poner en marcha el equipo a operar como motor de la compañía: dónde está WAM Innovation hoy.</div>
        </div>
        <div class="slide-footer" data-a>
          <span class="slide-num">Enric Mora · Dirección de Innovación</span>
          <span class="slide-num">01 / 09</span>
        </div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-01 CSS before `</style>`**

```css
  /* === SLIDE 01: PORTADA === */
  .cover-video { position:absolute; inset:0; width:100%; height:100%; object-fit:cover; }
  .cover-overlay {
    position:absolute; inset:0; background:rgba(8,8,8,.62);
    display:flex; flex-direction:column; justify-content:space-between;
    padding:var(--slide-pad-y) var(--slide-pad-x);
  }
  .cover-copy { max-width:640px; }
  .cover-eyebrow { font-size:13px; font-weight:500; letter-spacing:3px; text-transform:uppercase; color:var(--accent); margin-bottom:20px; }
  .cover-title { font-family:var(--font-title); font-size:clamp(40px,6.5vw,80px); font-weight:400; line-height:1.05; letter-spacing:-1px; }
  .cover-title em { font-style:italic; color:var(--accent); }
  .cover-sub { font-size:18px; color:#ccc; margin-top:20px; line-height:1.5; max-width:520px; }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-01-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'cover-video' index.html
```
Expected: `2` (one in the HTML `class`, one in the CSS rule)

- [ ] **Step 4: Visual check**

Reload `http://localhost:8000/index.html`. Confirm:
- The cover video plays automatically, muted, full-bleed, looping.
- A dark tint sits over the video so the text is legible.
- Top-left shows the small pink bar + "WAM" wordmark.
- Middle-lower area shows "Comité Ejecutivo · Julio 2026" in pink caps, then "Innovación, *a toda máquina*" in large serif with "a toda máquina" in italic pink, then the grey subtitle line.
- Bottom row shows "Enric Mora · Dirección de Innovación" on the left and "01 / 09" on the right.

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 1: portada con vídeo de fondo

Vídeo a pantalla completa con overlay oscuro y el bloque de texto de
apertura anclado abajo-izquierda, según la opción aprobada en brainstorming.
EOF
)"
```

---

### Task 3: Slide 2 — El titular (cifras 2×2 + sorpresa)

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.slide-intro`, `.slide-footer`, `.nav-key` from Task 1 (this is `.slide-intro`'s first consumer, but it was already defined in Task 1's stylesheet).
- Produces: `.stat-grid-2x2`, `.stat-tile`, `.stat-num`, `.stat-label`, `.stat-tag`, `.surprise-banner-big` — used only on this slide.

- [ ] **Step 1: Replace the slide-02 placeholder**

Replace:
```html
    <div class="slide" id="slide-02">
      <!-- SLIDE-02-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-02">
      <div class="content-top">
        <div class="section-tag" data-a>El titular</div>
        <div class="slide-title" data-a>En marcha en <em>todos los frentes</em></div>
      </div>
      <div class="content-body">
        <p class="slide-intro" data-a>En pocas semanas hemos pasado de montar el equipo a tener producto, pipeline y proyecto rodando en paralelo. Esto es lo que ya está en marcha:</p>
        <div class="stat-grid-2x2" data-a>
          <div class="stat-tile"><div class="stat-num">7</div><div class="stat-label">leads activos</div><div class="stat-tag">antes de lo previsto</div></div>
          <div class="stat-tile"><div class="stat-num">4</div><div class="stat-label">productos en producción</div><div class="stat-tag">en septiembre</div></div>
          <div class="stat-tile"><div class="stat-num">5</div><div class="stat-label">accelerators</div><div class="stat-tag">en industrialización</div></div>
          <div class="stat-tile"><div class="stat-num">1</div><div class="stat-label">nueva web</div><div class="stat-tag">lanza en septiembre</div></div>
        </div>
        <div class="surprise-banner-big" data-a><span class="plus-icon">+</span><span>Y una sorpresa: <b>Pulse</b>, nuestra app en un concurso internacional de Slack.</span></div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">02 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-02 CSS before `</style>`**

```css
  /* === SLIDE 02: EL TITULAR === */
  .stat-grid-2x2 { display:grid; grid-template-columns:1fr 1fr; grid-template-rows:1fr 1fr; gap:18px; flex:1; }
  .stat-tile { background:var(--surface); border:1px solid var(--surface-border); border-radius:14px; padding:24px; display:flex; flex-direction:column; justify-content:center; align-items:center; text-align:center; transition:border-color .2s; }
  .stat-tile:hover { border-color:rgba(255,126,255,.3); }
  .stat-num { font-family:var(--font-title); font-size:clamp(48px,6vw,80px); color:var(--accent); line-height:1; }
  .stat-label { font-size:19px; color:var(--text); margin-top:10px; font-weight:500; }
  .stat-tag { font-size:14px; color:darkgrey; margin-top:4px; }
  .surprise-banner-big { border:1px solid rgba(255,126,255,.3); background:rgba(255,126,255,.08); border-radius:14px; padding:20px 28px; font-size:18px; color:#f2f2f2; display:flex; align-items:center; justify-content:center; gap:16px; text-align:center; }
  .surprise-banner-big .plus-icon { font-size:26px; color:var(--accent); flex-shrink:0; }
  .surprise-banner-big b { color:var(--accent); }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-02-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'stat-tile' index.html
```
Expected: `6` (4 in HTML `class="stat-tile"`, 2 in CSS rules `.stat-tile {` and `.stat-tile:hover {`)

- [ ] **Step 4: Visual check**

Reload and press → once to reach slide 2. Confirm:
- A 2×2 grid of four tiles, each with a large pink serif number, a white label below it, and a smaller grey caption — text is centered, clearly legible, and the tiles fill most of the vertical space (not a thin row).
- Below the grid, a visible pink-tinted banner announcing Pulse.

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 2: el titular con el grid 2x2 de cifras clave

Grid centrado de 4 cifras (leads, productos, accelerators, web) más el
banner de la sorpresa de Pulse, según la revisión v3 aprobada en brainstorming.
EOF
)"
```

---

### Task 4: Slide 3 — Nueva web de innovación

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.setup-steps`/`.setup-step`/`.step-num`/`.step-content-title`/`.step-content-body`, `.slide-footer`, `.nav-key` from Task 1.
- Produces: `.web-layout`, `.browser-mockup`, `.browser-mockup-bar`, `.browser-mockup-dot`, `.browser-mockup-url`, `.browser-mockup-body`, `.mockup-eyebrow`, `.mockup-title`, `.mockup-cta` — used only on this slide.

- [ ] **Step 1: Replace the slide-03 placeholder**

Replace:
```html
    <div class="slide" id="slide-03">
      <!-- SLIDE-03-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-03">
      <div class="content-top">
        <div class="section-tag" data-a>Nueva web de innovación</div>
        <div class="slide-title" data-a>Una casa propia para <em>la innovación</em>, dentro de WAM</div>
      </div>
      <div class="content-body">
        <div class="web-layout" data-a>
          <div class="setup-steps">
            <div class="setup-step">
              <div class="step-num">1</div>
              <div><div class="step-content-title">Diseños aprobados</div><div class="step-content-body">El concepto visual ya está cerrado con Marketing Corporativo.</div></div>
            </div>
            <div class="setup-step">
              <div class="step-num">2</div>
              <div><div class="step-content-title">Integrada en wam.global</div><div class="step-content-body">No es un microsite aparte: refuerza que Innovación es de toda la compañía.</div></div>
            </div>
            <div class="setup-step">
              <div class="step-num">3</div>
              <div><div class="step-content-title">Desarrollo muy avanzado</div><div class="step-content-body">Queda cerrar desarrollo y contenido para tenerla lista.</div></div>
            </div>
            <div class="setup-step">
              <div class="step-num">4</div>
              <div><div class="step-content-title">Lanzamiento en septiembre</div><div class="step-content-body">Escaparate de accelerators y puerta de entrada al pipeline.</div></div>
            </div>
          </div>
          <div class="browser-mockup">
            <div class="browser-mockup-bar">
              <span class="browser-mockup-dot"></span><span class="browser-mockup-dot"></span><span class="browser-mockup-dot"></span>
              <div class="browser-mockup-url">wam.global/innovation</div>
            </div>
            <div class="browser-mockup-body">
              <div class="mockup-eyebrow">WAM</div>
              <div class="mockup-title">Innovación WAM</div>
              <button class="mockup-cta">Diagnóstico gratuito</button>
            </div>
          </div>
        </div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">03 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-03 CSS before `</style>`**

```css
  /* === SLIDE 03: NUEVA WEB === */
  .web-layout { display:grid; grid-template-columns:1.1fr 1fr; gap:32px; align-items:center; flex:1; }
  .browser-mockup { border:1px solid var(--surface-border); border-radius:14px; overflow:hidden; background:#0f0f0f; }
  .browser-mockup-bar { display:flex; align-items:center; gap:8px; padding:12px 16px; background:rgba(255,255,255,.03); border-bottom:1px solid var(--surface-border); }
  .browser-mockup-dot { width:9px; height:9px; border-radius:50%; background:rgba(255,255,255,.15); }
  .browser-mockup-url { margin-left:12px; font-size:12px; color:darkgrey; background:rgba(255,255,255,.04); border-radius:6px; padding:4px 12px; flex:1; }
  .browser-mockup-body { padding:56px 32px; display:flex; flex-direction:column; align-items:center; text-align:center; gap:14px; }
  .mockup-eyebrow { font-size:11px; font-weight:600; letter-spacing:3px; color:var(--accent); }
  .mockup-title { font-family:var(--font-title); font-size:30px; }
  .mockup-cta { margin-top:8px; background:var(--accent); color:#080808; border:none; border-radius:24px; padding:10px 22px; font-family:var(--font-body); font-weight:500; font-size:13px; cursor:default; }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-03-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'class="setup-step"' index.html
```
Expected: `4`

- [ ] **Step 4: Visual check**

Press → to reach slide 3. Confirm:
- Left column: 4 numbered rows (1–4) with title + description, matching the pptx bullets.
- Right column: a dark "browser window" mockup showing a fake URL bar (`wam.global/innovation`), the text "Innovación WAM", and a pink pill button "Diagnóstico gratuito".

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 3: nueva web de innovación

Lista de 4 pasos junto a un mockup de navegador simulando wam.global/innovation,
ya que el pptx origen no trae ninguna captura real.
EOF
)"
```

---

### Task 5: Slide 4 — Pipeline comercial

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.slide-intro`, `.slide-footer`, `.nav-key` from Task 1.
- Produces: `.pipeline-cards`, `.pipe-card`/`.pipe-card-hot`/`.pipe-card-cold`, `.pipe-card-label`, `.mini-grid-hot`/`.mini-card-hot`, `.mini-grid-cold`/`.mini-card-cold`/`.span2` — used only on this slide.

- [ ] **Step 1: Replace the slide-04 placeholder**

Replace:
```html
    <div class="slide" id="slide-04">
      <!-- SLIDE-04-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-04">
      <div class="content-top">
        <div class="section-tag" data-a>Pipeline comercial</div>
        <div class="slide-title" data-a>El pipeline llega <em>antes de lo previsto</em></div>
      </div>
      <div class="content-body">
        <p class="slide-intro" data-a>Trabajamos ya con siete cuentas, mucho más temprano de lo que esperábamos. Es la mejor señal de que la propuesta conecta.</p>
        <div class="pipeline-cards" data-a>
          <div class="pipe-card pipe-card-hot">
            <div class="pipe-card-label">Interés fuerte y temprano</div>
            <div class="mini-grid-hot">
              <div class="mini-card-hot"><span class="name">Motorland</span><span class="tag">Interés muy alto</span></div>
              <div class="mini-card-hot"><span class="name">Judaica</span><span class="tag">Interés muy alto</span></div>
            </div>
          </div>
          <div class="pipe-card pipe-card-cold">
            <div class="pipe-card-label">En fase inicial</div>
            <div class="mini-grid-cold">
              <div class="mini-card-cold"><span class="name">Lacer</span></div>
              <div class="mini-card-cold"><span class="name">Porcelanosa</span></div>
              <div class="mini-card-cold"><span class="name">Consum</span></div>
              <div class="mini-card-cold"><span class="name">Greenland</span></div>
              <div class="mini-card-cold span2"><span class="name">On Time</span></div>
            </div>
          </div>
        </div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">04 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-04 CSS before `</style>`**

```css
  /* === SLIDE 04: PIPELINE === */
  .pipeline-cards { display:grid; grid-template-columns:1fr 1.4fr; gap:20px; flex:1; }
  .pipe-card { border-radius:14px; padding:24px 26px; display:flex; flex-direction:column; }
  .pipe-card-hot { border:1px solid rgba(255,126,255,.32); background:rgba(255,126,255,.06); }
  .pipe-card-cold { border:1px solid var(--surface-border); background:var(--surface); }
  .pipe-card-label { font-size:13px; font-weight:600; letter-spacing:1.5px; text-transform:uppercase; margin-bottom:16px; }
  .pipe-card-hot .pipe-card-label { color:var(--accent); }
  .pipe-card-cold .pipe-card-label { color:darkgrey; }
  .mini-grid-hot { display:grid; grid-template-columns:1fr; gap:12px; flex:1; }
  .mini-card-hot { border:1px solid rgba(255,126,255,.25); background:rgba(255,126,255,.05); border-radius:10px; padding:18px 22px; display:flex; align-items:center; justify-content:space-between; }
  .mini-card-hot .name { font-family:var(--font-title); font-size:26px; }
  .mini-card-hot .tag { font-size:11px; color:var(--accent); text-transform:uppercase; letter-spacing:1px; font-weight:600; }
  .mini-grid-cold { display:grid; grid-template-columns:1fr 1fr; gap:12px; flex:1; }
  .mini-card-cold { border:1px solid var(--surface-border); background:rgba(255,255,255,.02); border-radius:10px; padding:18px 22px; display:flex; align-items:center; justify-content:center; }
  .mini-card-cold .name { font-family:var(--font-title); font-size:22px; color:#ddd; }
  .mini-card-cold.span2 { grid-column:span 2; }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-04-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'mini-card-hot\|mini-card-cold' index.html
```
Expected: `13` (7 lines in the HTML — 2 `mini-card-hot` items + 5 `mini-card-cold` items — plus 6 lines in the CSS block: `.mini-card-hot`, `.mini-card-hot .name`, `.mini-card-hot .tag`, `.mini-card-cold`, `.mini-card-cold .name`, `.mini-card-cold.span2`)

- [ ] **Step 4: Visual check**

Press → to reach slide 4. Confirm:
- Left card "Interés fuerte y temprano" (pink border) contains two stacked mini-cards: Motorland and Judaica, each with the account name large and an "Interés muy alto" tag.
- Right card "En fase inicial" (neutral/grey) contains a 2-column grid of 5 mini-cards: Lacer, Porcelanosa, Consum, Greenland, and On Time spanning the full width on its own row.
- Both cards' labels sit at the same vertical position (top), and mini-card typography is the same style/scale in both — no more inconsistency between the two blocks.

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 4: pipeline comercial

Dos cards contenedoras (interés fuerte / fase inicial), cada una con un
grid interno de mini-cards por cuenta, según la revisión v3 aprobada.
EOF
)"
```

---

### Task 6: Slide 5 — Proyectos en curso

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.cards-2`, `.card`/`.card-eyebrow`/`.card-title`/`.card-body`, `.accent-line`, `.slide-footer`, `.nav-key` from Task 1. No new CSS needed.

- [ ] **Step 1: Replace the slide-05 placeholder**

Replace:
```html
    <div class="slide" id="slide-05">
      <!-- SLIDE-05-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-05">
      <div class="content-top">
        <div class="section-tag" data-a>Proyectos en curso</div>
        <div class="slide-title" data-a>Cuatro productos entran en <em>producción en septiembre</em></div>
      </div>
      <div class="content-body">
        <div class="cards-2" data-a>
          <div class="card"><div class="card-eyebrow">1</div><div class="card-title">Hub de funcionalidades</div><div class="card-body">Punto único que reúne las capacidades de innovación.</div></div>
          <div class="card"><div class="card-eyebrow">2</div><div class="card-title">Agente de recomendación de compras</div><div class="card-body">Recomendación conversacional para el cliente.</div></div>
          <div class="card"><div class="card-eyebrow">3</div><div class="card-title">Try-on para agentes y web</div><div class="card-body">Prueba virtual de producto en agente y en la web.</div></div>
          <div class="card"><div class="card-eyebrow">4</div><div class="card-title">Agente de ventas para Commerce Cloud</div><div class="card-body">Venta asistida integrada en Commerce Cloud.</div></div>
        </div>
        <div class="accent-line" data-a>"Objetivo: los cuatro al 100% de disponibilidad para septiembre."</div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">05 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-05-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -o 'Agente de ventas para Commerce Cloud' index.html | wc -l
```
Expected: `1`

- [ ] **Step 3: Visual check**

Press → to reach slide 5. Confirm a 2×2 grid of four cards (Hub de funcionalidades, Agente de recomendación de compras, Try-on para agentes y web, Agente de ventas para Commerce Cloud), each numbered, with the goal quote below in italic pink serif.

- [ ] **Step 4: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 5: proyectos en curso

Grid 2x2 con los cuatro productos que entran en producción en septiembre,
reutilizando el componente de card compartido.
EOF
)"
```

---

### Task 7: Slide 6 — Industrialización

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: same shared components as Task 6. No new CSS needed.

- [ ] **Step 1: Replace the slide-06 placeholder**

Replace:
```html
    <div class="slide" id="slide-06">
      <!-- SLIDE-06-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-06">
      <div class="content-top">
        <div class="section-tag" data-a>Industrialización</div>
        <div class="slide-title" data-a>Convertimos proyectos en <em>producto reutilizable</em></div>
      </div>
      <div class="content-body">
        <div class="cards-2" data-a>
          <div class="card"><div class="card-title">Sira &amp; Diana</div><div class="card-body">Consultas sobre documentación corporativa en Slack y otras plataformas.</div></div>
          <div class="card"><div class="card-title">Enric</div><div class="card-body">Gestión de agendas.</div></div>
          <div class="card"><div class="card-title">Enric v2</div><div class="card-body">Avatares sintéticos.</div></div>
          <div class="card"><div class="card-title">Anna</div><div class="card-body">Interfaces visuales a medida para agentes.</div></div>
        </div>
        <div class="accent-line" data-a>"Estandarizamos el código de proyectos ya probados para paquetizarlos: vendemos IP e impacto, no horas."</div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">06 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-06-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -o 'Avatares sintéticos' index.html | wc -l
```
Expected: `1`

- [ ] **Step 3: Visual check**

Press → to reach slide 6. Confirm a 2×2 grid of four cards: Sira & Diana, Enric, Enric v2, Anna, each with its one-line description, and the accent quote below.

- [ ] **Step 4: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 6: industrialización

Grid 2x2 con los cuatro accelerators (Sira & Diana, Enric, Enric v2, Anna).
EOF
)"
```

---

### Task 8: Slide 7 — Observabilidad

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.content-body-centered`, `.slide-intro`, `.accent-line`, `.slide-footer`, `.nav-key` from Task 1.
- Produces: `.impact-card`, `.impact-card-label`, `.impact-card-title`, `.accent-line-big` — used only on this slide.

- [ ] **Step 1: Replace the slide-07 placeholder**

Replace:
```html
    <div class="slide" id="slide-07">
      <!-- SLIDE-07-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-07">
      <div class="content-top">
        <div class="section-tag" data-a>Observabilidad</div>
        <div class="slide-title" data-a>Medimos el <em>impacto real</em> en el cliente</div>
      </div>
      <div class="content-body content-body-centered">
        <p class="slide-intro" data-a>Estamos construyendo un módulo de observabilidad para ver cómo impactan nuestras soluciones en cada cliente.</p>
        <div class="impact-card" data-a>
          <div class="impact-card-label">Impacto en cliente</div>
          <div class="impact-card-title">Adopción · uso · resultado, por cuenta</div>
        </div>
        <div class="accent-line accent-line-big" data-a>"Cierra el círculo del modelo: si medimos el impacto, podemos venderlo — y demostrar valor cuenta a cuenta."</div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">07 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-07 CSS before `</style>`**

```css
  /* === SLIDE 07: OBSERVABILIDAD === */
  .impact-card { border:1px solid rgba(255,126,255,.3); background:rgba(255,126,255,.06); border-radius:16px; padding:40px 56px; display:inline-flex; flex-direction:column; gap:8px; align-self:center; }
  .impact-card-label { font-size:12px; font-weight:600; letter-spacing:2px; text-transform:uppercase; color:var(--accent); }
  .impact-card-title { font-family:var(--font-title); font-size:28px; }
  .accent-line-big { font-size:28px; max-width:760px; align-self:center; text-align:left; }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-07-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'impact-card' index.html
```
Expected: `6` (3 HTML lines — `impact-card`, `impact-card-label`, `impact-card-title` classes, each matching the substring `impact-card` — plus the 3 matching CSS rules `.impact-card`, `.impact-card-label`, `.impact-card-title`)

- [ ] **Step 4: Visual check**

Press → to reach slide 7. Confirm the slide feels visibly lighter/airier than the others (less density): intro paragraph, a single centered pink-tinted "Impacto en cliente" card, then the large italic quote below — all centered.

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 7: observabilidad

Slide deliberadamente ligera (puente antes de la sorpresa de Pulse): una
única card destacada de impacto en cliente más la cita a gran tamaño.
EOF
)"
```

---

### Task 9: Slide 8 — La sorpresa final: Pulse

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.content-body-centered`, `.slide-intro`, `.slide-footer`, `.nav-key` from Task 1.
- Produces: `.pulse-teaser`, `.pulse-play-btn`, `.pulse-teaser-label` — used only on this slide.

- [ ] **Step 1: Replace the slide-08 placeholder**

Replace:
```html
    <div class="slide" id="slide-08">
      <!-- SLIDE-08-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-08">
      <div class="content-top">
        <div class="section-tag" data-a>La sorpresa final</div>
        <div class="slide-title" data-a>Pulse: competimos en la <em>liga internacional</em></div>
      </div>
      <div class="content-body content-body-centered">
        <p class="slide-intro" data-a>Una app que hemos creado para el concurso internacional organizado por Slack. Lo vemos mejor en vídeo:</p>
        <a class="pulse-teaser" data-a href="https://www.youtube.com/watch?v=MKBM9_MWzcA" target="_blank" rel="noopener">
          <div class="pulse-play-btn">▶</div>
          <div class="pulse-teaser-label">Ver el vídeo de Pulse</div>
        </a>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">08 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-08 CSS before `</style>`**

```css
  /* === SLIDE 08: PULSE === */
  .pulse-teaser {
    display:flex; flex-direction:column; align-items:center; gap:18px;
    border:1px solid rgba(255,126,255,.3); background:rgba(255,126,255,.06);
    border-radius:20px; padding:56px 80px; cursor:pointer; text-decoration:none;
    transition:border-color .2s, transform .2s; align-self:center;
  }
  .pulse-teaser:hover { border-color:rgba(255,126,255,.6); transform:translateY(-3px); }
  .pulse-play-btn {
    width:84px; height:84px; border-radius:50%; background:var(--accent);
    color:#080808; display:flex; align-items:center; justify-content:center;
    font-size:30px; padding-left:6px;
  }
  .pulse-teaser-label { font-size:15px; color:var(--text); letter-spacing:.5px; }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-08-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'https://www.youtube.com/watch?v=MKBM9_MWzcA' index.html
```
Expected: `1`

- [ ] **Step 4: Visual check**

Press → to reach slide 8. Confirm a centered pink-bordered teaser card with a solid pink play button and the label "Ver el vídeo de Pulse". Click it and confirm it opens the YouTube URL in a new browser tab.

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 8: la sorpresa final de Pulse

Teaser centrado que enlaza al vídeo de Pulse en YouTube en una pestaña
nueva, ya que no existe un archivo de vídeo local para Pulse en el proyecto.
EOF
)"
```

---

### Task 10: Slide 9 — Lo que viene (cierre)

**Files:**
- Modify: `index.html`

**Interfaces:**
- Consumes: `.section-tag`, `.slide-title`, `.content-top`, `.content-body`, `.slide-footer`, `.nav-key` from Task 1.
- Produces: `.checklist`, `.checklist-item`, `.check-icon`, `.checklist-title`, `.checklist-body`, `.closing-line` — used only on this slide.

- [ ] **Step 1: Replace the slide-09 placeholder**

Replace:
```html
    <div class="slide" id="slide-09">
      <!-- SLIDE-09-CONTENT -->
    </div>
```
with:
```html
    <div class="slide" id="slide-09">
      <div class="content-top">
        <div class="section-tag" data-a>Lo que viene</div>
        <div class="slide-title" data-a>Septiembre: <em>todo converge</em></div>
      </div>
      <div class="content-body">
        <div class="checklist" data-a>
          <div class="checklist-item"><span class="check-icon">✓</span><div><div class="checklist-title">Web live</div><div class="checklist-body">El escaparate de innovación, en wam.global.</div></div></div>
          <div class="checklist-item"><span class="check-icon">✓</span><div><div class="checklist-title">4 productos en producción</div><div class="checklist-body">Hub, recomendador, try-on y agente de ventas.</div></div></div>
          <div class="checklist-item"><span class="check-icon">✓</span><div><div class="checklist-title">Accelerators listos</div><div class="checklist-body">Sira &amp; Diana, Enric, Enric v2 y Anna, paquetizados.</div></div></div>
          <div class="checklist-item"><span class="check-icon">✓</span><div><div class="checklist-title">Impacto medido</div><div class="checklist-body">Observabilidad activa cuenta a cuenta.</div></div></div>
        </div>
        <div class="closing-line" data-a>Innovación ya no es una promesa. <em>Está rodando.</em></div>
      </div>
      <div class="slide-footer" data-a>
        <div class="slide-num">09 / 09</div>
        <div class="nav-hint"><span class="nav-key">←</span><span class="nav-key">→</span></div>
      </div>
    </div>
```

- [ ] **Step 2: Add slide-09 CSS before `</style>`**

```css
  /* === SLIDE 09: LO QUE VIENE === */
  .checklist { display:flex; flex-direction:column; gap:14px; }
  .checklist-item { display:flex; align-items:flex-start; gap:18px; background:var(--surface); border:1px solid var(--surface-border); border-radius:12px; padding:18px 22px; }
  .check-icon { font-size:20px; color:var(--accent); flex-shrink:0; line-height:1.4; }
  .checklist-title { font-size:18px; font-weight:500; color:var(--text); margin-bottom:4px; }
  .checklist-body { font-size:15px; color:darkgrey; line-height:1.5; }
  .closing-line { font-family:var(--font-title); font-size:clamp(26px,3.6vw,40px); line-height:1.25; color:var(--text); margin-top:8px; }
  .closing-line em { font-style:italic; color:var(--accent); }
```

- [ ] **Step 3: Verify**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'SLIDE-09-CONTENT' index.html
```
Expected: `0`

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'checklist-item'  index.html
```
Expected: `5` (4 in HTML `class="checklist-item"`, 1 in the CSS rule `.checklist-item {`)

- [ ] **Step 4: Visual check**

Press → to reach slide 9 (the last one). Confirm 4 checklist rows each with a pink ✓, a bold title, and a grey description, followed by the large closing line "Innovación ya no es una promesa. *Está rodando.*" with the second sentence in italic pink. Confirm the footer reads "09 / 09" and pressing → again does nothing (already at the last slide, no error in console).

- [ ] **Step 5: Commit**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Añade la slide 9: lo que viene, cierre de la presentación

Checklist de los 4 hitos de septiembre y la frase de cierre del pptx.
No se añade ninguna slide adicional tipo "Gracias", por decisión del cliente.
EOF
)"
```

---

### Task 11: Integración final — recorrido completo y QA

**Files:**
- Modify: `index.html` only if the checks below surface a defect (unexpected — everything should already be correct from Tasks 1–10).

**Interfaces:**
- Consumes: the fully assembled 9-slide deck from Tasks 1–10.
- Produces: nothing new — this is the final acceptance pass before considering the deck done.

- [ ] **Step 1: Structural sanity check across the whole file**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'CONTENT -->' index.html
```
Expected: `0` (no placeholder comments left anywhere)

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && grep -c 'data-a' index.html
```
Expected: a number greater than `30` (every slide has multiple `data-a` fade-in elements — this just confirms none of the slides were left inert)

- [ ] **Step 2: Full manual walkthrough in the browser**

With the server still running (`python3 -m http.server 8000` from Task 1), open `http://localhost:8000/index.html` in a fresh tab and:
- Open the browser console and confirm it is empty of errors/warnings from start to finish of the walkthrough below.
- From slide 1, press → eight times to reach slide 9, reading each slide's content against the checklist already confirmed in Tasks 2–10.
- Press ← eight times back to slide 1, confirming the reverse transition also animates correctly.
- Click each of the 9 progress dots directly (out of order, e.g. 1 → 5 → 2 → 9) and confirm it jumps to the right slide without visual glitches or console errors.
- On slide 8, confirm the Pulse link still opens `https://www.youtube.com/watch?v=MKBM9_MWzcA` in a new tab.
- Resize the browser window (or use dev tools device toolbar) to a narrower width and confirm the whole 1440×900 stage scales down uniformly and stays centered, with no clipping or scrollbars.

- [ ] **Step 3: Commit (only if Step 1 or Step 2 required a fix)**

```bash
cd "/Users/enric/Documents/code/exco-julio_26" && git add index.html && git commit -m "$(cat <<'EOF'
Corrige hallazgos de la revisión final de la presentación

EOF
)"
```

If no fix was needed, skip this step — Task 10's commit is already the final state of the deck.

---
