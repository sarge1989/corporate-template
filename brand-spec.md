# CPF Brand Spec

Extracted from the CPFB Corporate Identity Guide (Jan 2026).
Used as `:root` tokens by `index.html`.

## Primary palette

| Token | Value | Source |
|---|---|---|
| `--cpf-green` | `#045941` | RGB 4·89·65 · Pantone 343 (primary corporate green) |
| `--cpf-green-deep` | `#034735` | CPF Green · Multiply 25% — motif overlay |
| `--cpf-mint` | `#E8F1ED` | Default light slide background (matches PPT spec p.55) |
| `--cpf-paper` | `#F3F7F4` | Lighter mint, used for content surface |
| `--surface` | `#FFFFFF` | Cards, inset panels |
| `--fg` | `#1A1A1A` | Body text on light |
| `--fg-soft` | `#3A3A3A` | Subdued body |
| `--muted` | `#6B6B6B` | Captions, meta |
| `--border` | `#D6E2DC` | Hairlines on mint |

## Secondary palette (corporate guide p.20)

| Token | Value | Pantone |
|---|---|---|
| `--pine-green` | `#134F4E` | 3302 U |
| `--turquoise` | `#1AA594` | 7473 U |
| `--lime` | `#A5CF4C` | 382 U |
| `--orange` | `#E69324` | 130 U |
| `--gold` | `#FFE07F` | 127 U |

Status colors derived from above: success = lime, warn = orange, danger = a custom red kept out of brand by default.

## Typography

Roboto only (corporate guide p.21). Loaded via Google Fonts.

| Token | Stack | Weight | Use |
|---|---|---|---|
| `--font-display` | `'Roboto', system-ui, sans-serif` | 700 (Bold) | Headlines, cover titles, big stats |
| `--font-body` | `'Roboto', system-ui, sans-serif` | 400 (Regular) | Sub-heads, paragraph body |
| `--font-light` | `'Roboto', system-ui, sans-serif` | 300 (Light) | Long body copy, subtitles |
| `--font-mono` | `ui-monospace, 'JetBrains Mono', monospace` | 400 | Slide counter, kicker, page metadata |

CPF guide does not specify a monospace face — mono is used sparingly for the slide-number footer and kicker labels only, in a system stack so no extra font load.

## Posture rules (observed from guide pp. 6, 28–31, 54–57)

1. **Mint cream backgrounds, never pure white.** Inside pages are `#E8F1ED`-ish, with a true-white surface only for inset cards / tables.
2. **The CPF green is a panel color**, not a body-text color. Reserve solid green for hero panels (covers, dividers, big stats, quotes, closing). Inside-page text is dark grey.
3. **Key motif is decorative wallpaper only.** Cropped tight (never centred on the full keyhole — guide p.29). On dark panels it is the *primary* visual identity; never lay text over the brightest part of the motif.
4. **Logo placement.** Cover = bottom right of the green panel. Divider = top right of the mint area. Inside pages = optional, footer-right.
5. **Design bar at top of inside pages.** A 24px-tall solid CPF green band with a tiny strip of motif on the right side (guide p.55).
6. **Section divider has motif bar at the bottom**, taking up ~25% of the page.
7. **No drop shadows.** Brand is flat. Inset cards get a 1px border, no shadow.
8. **No rounded cards on inside content.** Hairline borders + whitespace do the work. Icons are allowed in rounded-corner squares (guide p.32) but content cards stay square.
9. **One accent color per slide.** Default = CPF Green. Variants pull from the secondary palette for color-coded sections, but never mixed within a single slide.
10. **Slide counter footer**: `Slide X of YY` bottom-left, mono, low opacity.

## How `index.html` uses this

The template binds the CPF tokens above into its `:root` block. All chrome, color references, and font stacks resolve through CSS variables, so future re-skins (sub-brand, dark mode, holiday theme) are a single block of variable overrides away.
