# CPF Slide Template — for OpenDesign

A CPF-branded slide template (16 layouts, on-brand colours, 16:9 widescreen) built to be opened and edited in **[OpenDesign](https://open-design.ai/)**.

The design lives in `index.html` — that's the canvas OpenDesign renders. A pre-rendered PowerPoint version (`CPF-Slide-Template.pptx`) is also included for anyone who just wants to drop into PowerPoint / Keynote / Google Slides.

---

## Use this with OpenDesign

The usual route is to import a Claude Design ZIP. This repo skips the zip — clone it once and point OpenDesign at the folder.

1. **Install OpenDesign** — https://open-design.ai/
2. **Clone this repo** somewhere you'll remember:
   ```bash
   git clone https://github.com/sarge1989/corporate-template.git
   cd corporate-template
   pwd      # copy this path
   ```
3. **In OpenDesign → New prototype**, paste the path into the `/path/to/project` field at the bottom and click **Open folder**. (Skip the "Import Claude Design ZIP" button — that's for the zip flow.)
4. Once the project opens, go to **Share → Save as template**.
5. New decks can now start from that saved template — leaving the cloned repo clean for the next person.

---

## Sample workflow: create a new deck

The template gives you the visual container. **`instructions.md`** gives opendesign the principles for what goes on each slide. Combine them with a brief `outline.md` you write yourself, and let OpenDesign do the layout.

1. **Draft `outline.md`** — one section per slide, each with a working title and the content you want on it. Keep it as plain markdown; no need to think about layout yet.

   ```markdown
   # Q1 2026 — Member Engagement Review

   ## Slide 1 — Cover

   Q1 2026 Engagement Review
   Presented by [Team] · [Date]

   ## Slide 2 — Members grew significantly in the last year.

   4.2M active members — up 8% YoY

   ## Slide 3 — Much of this was driven by new mobile onboarding flow

   - New mobile onboarding flow shipped Feb 12
   - Outreach campaign in low-engagement segments
   - Improved retention in 35–44 age band
     ...
   ```

2. **Start a new OpenDesign project from the saved template** (the one you saved in step 4 above).

3. **Drop `outline.md` into the project files** so OpenDesign can read it alongside `instructions.md` and `brand-spec.md`.

4. **Kick off with this prompt:**

   > Build this deck from `outline.md`. For each slide listed there:
   >
   > 1. Use the title and content from `outline.md` — don't paraphrase or invent.
   > 2. Follow the principles and instructions in `instructions.md` as you help me create the deck.
   > 3. Pick the most fitting layout from the 16 in the template (cover, section divider, bullets, KPI dashboard, timeline, comparison, quote, etc.) based on the shape of the content.
   > 4. Stay on-brand per `brand-spec.md` (CPF green `#045941`, Roboto, motif rules, logo usage).
   >
   > Don't add slides that aren't in the outline. Don't drop slides that are. If a slide's content doesn't fit any layout cleanly, ask before improvising.

5. **Review and tighten.** Re-read `instructions.md` once the draft is up — fix titles that don't carry the story, cut density, replace any remaining `[bracketed placeholders]`.

---

## Don't have OpenDesign? Use the .pptx

`CPF-Slide-Template.pptx` is a pre-built deliverable. Open it in PowerPoint / Keynote / Google Slides, save a copy, replace the `[bracketed placeholders]`, delete the layouts you don't need.

---

## What's in the deck

| #   | Layout                                 |
| --- | -------------------------------------- |
| 1   | Cover (dark green hero)                |
| 2   | Section divider (mint with green band) |
| 3   | Title + bullet list                    |
| 4   | Content left, image right (60 / 40)    |
| 5   | Image left, content right (40 / 60)    |
| 6   | Big single-stat callout (dark)         |
| 7   | KPI dashboard — 4 stats in a row       |
| 8   | Two-column comparison (Before / After) |
| 9   | Timeline — 5 milestones                |
| 10  | Quote / testimonial (dark)             |
| 11  | Process pipeline — 5 numbered steps    |
| 12  | Data table                             |
| 13  | Org chart — 1 top + 4 children         |
| 14  | Sidebar bullets (5 / 7 split)          |
| 15  | Full-bleed image with caption          |
| 16  | Thank you / Q & A                      |

---

## Files in this repo

| File                                                              | Purpose                                                       |
| ----------------------------------------------------------------- | ------------------------------------------------------------- |
| `index.html`                                                      | **The OpenDesign canvas** — rendered when you open the folder |
| `CPF-Slide-Template.pptx`                                         | Pre-rendered PowerPoint version of the same 16 layouts        |
| `instructions.md`                                                 | Content guide — read before drafting                          |
| `brand-spec.md`                                                   | Colour tokens, fonts, motif rules                             |
| `build-pptx.js`                                                   | Generator script for the .pptx — edit to modify the template  |
| `package.json`                                                    | npm manifest for the .pptx generator                          |
| `logo-cpf-green.png`                                              | CPF seal — green-on-transparent, used on light / mint slides  |
| `logo-cpf-white.png`                                              | CPF seal — white knock-out, used on dark green slides         |
| `January-2026_Corporate-identity-Guide-FA_compressed_removed.pdf` | Source brand guide (Jan 2026 edition)                         |
