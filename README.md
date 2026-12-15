# Big Data Analytics in Telecom — Group 8

CS 7B group presentation: customer churn prediction and network optimization
(Telenor Pakistan and Airtel case studies). Presented 16 December 2026.

**Group 8**
- Safia Khanam — 01-134232-163
- Syed Muhammad Hamza Sultan — 01-134232-178
- Syed Muhammad Murtajiz Shah Bukhari — 01-134232-179

## The website

A proper static frontend — no build step. Deploy this repo on Vercel with
default settings (root directory = repo root) and open the link.

```
index.html                  page shell, meta/OG tags, structured data
404.html                    not-found page
sitemap.xml · robots.txt    search-engine files (presentation-bda.vercel.app)
vercel.json                 clean URLs + cache/security headers
site.webmanifest            installable / fullscreen on phones
assets/
  css/main.css              all styling, incl. mobile layouts
  js/app.js                rendering, Morph animations, controls, notes
  js/slides-data.js         generated slide shapes + speaker notes (do not hand-edit)
  favicon.svg
presentation/
  Group8-bda-presentation.pptx   PowerPoint deck (Morph transitions)
  Group8-bda-presentation.pdf    PDF fallback
  Group_8_Telecom_Presenter_Run_Sheet.txt
  build_site.py             regenerates assets/js/slides-data.js from the PPTX
  build_html.py             older single-file HTML generator (kept for reference)
```

### Morph animations, like the PPT slideshow

The web deck mirrors the PowerPoint Morph transition: shared shapes — title,
kicker, signal dot, progress line, cards, definition strips, rings and bars —
glide, resize and recolour into their next-slide position over ~1.15s, text
crossfades mid-morph, new shapes rise in staggered, arrows draw themselves,
bars grow, and leaving shapes fade out. The signal rings pulse and the
progress dot travels across the footer exactly like the slideshow.

### Controls

- `→` / `Space` / click right side / swipe left — next slide
- `←` / click left side / swipe right — previous slide
- `N` or the **Notes** button — speaker notes (hidden until explicitly opened)
- `O` — slide overview · `F` — fullscreen · `B` — blackout · `W` — whiteout
- `L` — laser pointer · `Home`/`End` — first/last slide · number keys jump
- Timer button starts/pauses the presentation timer (double-click resets)
- Deep link to a slide with `#7`, `#15`, etc.
- Two windows of the deck on the same machine stay in sync automatically.

### Mobile + speaker notes on your phone

Fully responsive: the slide scales to any screen (landscape recommended;
portrait shows a rotate tip), tap targets are thumb-sized, and swipe changes
slides. Speaker notes open as a clean full-screen sheet on mobile with a big
close button, Prev/Next controls, slide counter and an A+ text-size toggle;
swiping sideways inside notes also changes slide without breaking vertical
scrolling of long notes. Notes render as scannable bullets — one per
sentence — with key numbers, tools and case names bolded in amber.

For a notes-only presenter view, open the deployed link with `?notes` added,
e.g. `https://your-deployment.vercel.app/?notes#7` — full-screen notes for
that slide, with Prev/Next to move as you present. Keep the phone's slide
number matching the classroom screen; a static site cannot sync across
different devices by itself.

Speaker split: Safia slides 1–5 · Hamza slides 6–9 · Murtajiz slides 10–15.
Slide 16 is a plain-English glossary appendix for Q&A.

### Editing

Edit the PPTX, then regenerate the web data:

```bash
pip install python-pptx
python presentation/build_site.py
```

Commit and push — Vercel redeploys automatically.
