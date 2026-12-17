# Visual Theme Tokens (12 Built-in Themes + Custom Extraction)

Every theme is a pure design-token dictionary decoupled from scenarios. Any theme can pair with any scenario, and individual tokens can be overridden via `theme_overrides` in `deck.json`.

## Built-in Theme Catalog

| Theme ID | Display Name | Primary | Accent | Light Bg | Surface | Dark Bg | Mood |
|---|---|---|---|---|---|---|---|
| `editorial_navy` | Mist Prussian Business | `#123B59` | `#C97A4B` | `#F6F8FA` | `#FFFFFF` | `#123B59` | Executive, calm, authoritative |
| `swiss_minimal` | Swiss Grid Minimal | `#111111` | `#D93829` | `#FFFFFF` | `#F7F7F7` | `#111111` | Sharp, modernist, architectural |
| `midnight_tech` | Midnight Tech Pulse | `#0F172A` | `#06B6D4` | `#F1F5F9` | `#FFFFFF` | `#0B1120` | Product launch, AI, software |
| `warm_editorial` | Warm Paper Editorial | `#2B2A27` | `#B86B43` | `#F8F5F0` | `#FFFDF9` | `#24221F` | Magazine, hospitality, lifestyle |
| `academic_clean` | Academic Clean Slate | `#1E3A5F` | `#2B6CB0` | `#FFFFFF` | `#F8FAFC` | `#1A2E4C` | Defense, research, courseware |
| `institutional_emerald` | Institutional Emerald | `#134E4A` | `#B48A3E` | `#F4F7F6` | `#FFFFFF` | `#0F3D3A` | Finance, annual review, ESG |
| `bold_studio` | Bold Studio Contrast | `#1D4ED8` | `#EA580C` | `#FFFBF2` | `#FFFFFF` | `#1E293B` | Marketing, creative campaign |
| `zen_wabi` | Zen Wabi-Sabi | `#3F4238` | `#8C6D46` | `#F3F1EC` | `#FAF9F6` | `#2D3028` | Minimalist brand, portfolio |
| `blueprint_mono` | Blueprint Engineering | `#1E3A8A` | `#0284C7` | `#F0F5FA` | `#FFFFFF` | `#0F2557` | Technical spec, systems |
| `soft_saas` | Soft Modern SaaS | `#3730A3` | `#0D9488` | `#F5F6FB` | `#FFFFFF` | `#1E1B4B` | SaaS, team sync, product |
| `keynote_stage` | Keynote Stage Contrast | `#0A0A0A` | `#2563EB` | `#FAFAFA` | `#FFFFFF` | `#0A0A0A` | Big-screen keynote, pitch |
| `archive_press` | Archive Press Classic | `#292524` | `#991B1B` | `#F4EFE6` | `#FBF9F4` | `#1C1917` | History, deep-dive essay |

## Polarity Rhythm Rules

- Use `polarity: "dark"` on `cover`, `section`, `statement`, or `closing` slides to establish visual cadence.
- Use `polarity: "light"` on data-heavy slides (`table`, `chart_with_insights`, `quad_cards`, `roadmap`) for maximum legibility.
- Dark-first themes (`midnight_tech`, `keynote_stage`) may use `polarity: "dark"` across most slides while keeping body text contrast >= 7:1.

## Custom Theme and Brand Extraction

When the user supplies brand hex codes, a website palette, or reference photos:

1. Start from the closest built-in `theme` ID.
2. Override any token inside `theme_overrides`:
   - `primary`, `secondary`, `accent`, `bg_light`, `bg_dark`, `surface_light`, `surface_dark`, `text_dark`, `text_muted`, `text_light`, `border_light`, `font_title`, `font_body`, `card_radius`.
3. Verify contrast with `lint_deck.py` before export.
