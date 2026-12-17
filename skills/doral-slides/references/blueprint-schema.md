# Doral Slides Semantic Blueprint Schema (`deck.json`)

Write `work/deck.json` in UTF-8 JSON matching this schema. The linter (`scripts/lint_deck.py`) and renderer (`scripts/build_pptx.py`) consume this exact contract.

## Top-Level Object

```json
{
  "meta": {
    "title": "Deck Title",
    "subtitle": "Optional subtitle",
    "author": "Author or Team",
    "date": "2026-12",
    "lang": "zh-CN",
    "canvas": "16:9",
    "scenario": "client_pitch",
    "theme": "editorial_navy",
    "theme_overrides": {},
    "footer_text": "Optional running footer"
  },
  "slides": [
    {
      "id": "s01",
      "layout": "cover",
      "polarity": "dark",
      "kicker": "OPTIONAL KICKER",
      "title": "Slide Title",
      "subtitle": "Optional subtitle",
      "notes": "Spoken presenter notes for this slide.",
      "content": {}
    }
  ]
}
```

### Supported `canvas` Values

- `16:9` (13.333 x 7.5 in, default)
- `4:3` (10.0 x 7.5 in)
- `3:4` (7.5 x 10.0 in, Xiaohongshu / portrait cards)
- `1:1` (10.0 x 10.0 in, square social cards)
- `9:16` (7.5 x 13.333 in, vertical story)
- `a4` (8.27 x 11.69 in, printable handout)

## Supported Slide `layout` Types

### 1. `cover`
- `content`: `{ "badge_value": "34%", "badge_label": "Optional highlight", "meta_line": "Author | Date", "image": "optional/path.jpg" }`

### 2. `statement` (Section Divider or Big Quote)
- `content`: `{ "quote": "Large focal statement", "attribution": "Optional context or source" }`

### 3. `kpi_trio` (2 to 4 KPI Metric Cards + Optional Bottom Takeaway)
- `content`:
  ```json
  {
    "metrics": [
      { "label": "Metric Name", "value": "68%", "detail": "Short explanation", "tag": "Optional tag", "accent": "primary|accent|secondary" }
    ],
    "takeaway_title": "Optional bottom bar heading",
    "takeaway_body": "Optional 1-2 line synthesis"
  }
  ```

### 4. `table` (Native PowerPoint Table + Optional Insight Callout)
- `content`:
  ```json
  {
    "headers": ["Dimension", "Option A", "Option B"],
    "rows": [["Row 1", "Val A", "Val B"]],
    "highlight_col": 2,
    "callout": "Optional strategic takeaway below table"
  }
  ```

### 5. `quad_cards` (2x2 Grid of 4 Numbered or Icon Cards)
- `content`:
  ```json
  {
    "cards": [
      { "num": "01", "title": "Card Title", "subtitle": "Short lead", "body": "2 concise lines max." }
    ]
  }
  ```

### 6. `chart_with_insights` (Native PowerPoint Chart with Embedded Excel Data + Right Insight Panel)
- `content`:
  ```json
  {
    "chart": {
      "type": "bar|column|line|pie|doughnut",
      "title": "Chart Title",
      "categories": ["Cat A", "Cat B", "Cat C"],
      "series": [
        { "name": "Series 1", "values": [98400, 106080, 116640] }
      ],
      "number_format": "#,##0"
    },
    "insights": [
      { "title": "Insight 1", "value": "+92,160", "detail": "Short supporting note", "highlight": false }
    ],
    "footnote": "Optional methodology note"
  }
  ```

### 7. `roadmap` (3 to 4 Sequential Phases + Optional Bottom Principles Bar)
- `content`:
  ```json
  {
    "phases": [
      { "label": "Day 1-30", "title": "Phase Name", "bullets": ["Item 1", "Item 2", "Item 3"] }
    ],
    "principles_title": "Optional bottom bar title",
    "principles": [
      { "title": "Principle 1", "detail": "Short explanation" }
    ]
  }
  ```

### 8. `two_column` (Flexible Left/Right Narrative or Comparison)
- `content`:
  ```json
  {
    "left": { "title": "Left Heading", "bullets": ["Point 1", "Point 2"], "highlight": false },
    "right": { "title": "Right Heading", "bullets": ["Point 1", "Point 2"], "highlight": true }
  }
  ```

### 9. `image_split` (Asset-First Photo + Structured Copy)
- `content`:
  ```json
  {
    "image": "path/to/photo.jpg",
    "image_side": "left|right",
    "fit": "cover|contain",
    "caption": "Optional caption",
    "heading": "Right/Left copy heading",
    "bullets": ["Point 1", "Point 2", "Point 3"]
  }
  ```

### 10. `image_gallery` (2 to 4 User Photos with Captions)
- `content`:
  ```json
  {
    "items": [
      { "image": "path/to/img1.jpg", "title": "Caption 1", "detail": "Optional note" }
    ]
  }
  ```

### 11. `closing` (Summary + Next Steps / Contact)
- `content`:
  ```json
  {
    "summary_points": ["Key action 1", "Key action 2", "Key action 3"],
    "cta": "Call to action or contact line"
  }
  ```

### Optional Escape Hatch: `freeform_elements`
Any slide may include an optional `freeform_elements` array for custom native shapes or callouts using normalized `0.0-1.0` coordinates (`x`, `y`, `w`, `h`):
```json
"freeform_elements": [
  { "type": "pill|rect|text", "x": 0.72, "y": 0.14, "w": 0.22, "h": 0.08, "text": "Scenario Data", "fill": "#C97A4B", "text_color": "#FFFFFF" }
]
```
