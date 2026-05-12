---
name: knight-pptx-generator-skill
description: Use when Codex must generate a new PowerPoint presentation from scratch given a topic, outline, or requirements. Automatically creates professional slides with GPT-generated illustrations, Chinese text support, consistent styling, and structured layouts.
---

# Knight PPTX Generator

## Scope

Use this for **creating new PowerPoint presentations from scratch**:

- A topic or title that needs a full slide deck (e.g., "北京邮电大学介绍").
- An outline or bullet list that must become a visual presentation.
- A request for a themed PPT with auto-generated illustrations.
- A bilingual (Chinese + English) professional presentation.

Do not use this for rebuilding existing slide images into editable PPTs — use `knight-imagetopptx-skill` for that.

## Core Rule

Generate a complete, professional, immediately-presentable PPTX using `python-pptx` with GPT-generated illustrations via the image generation API.

### Text & Layout

- All text as native PowerPoint objects (editable, searchable).
- Chinese text must set `ea` typeface (Microsoft YaHei) via OOXML to render correctly.
- Support title slides, content slides, card layouts, stat bars, timelines, and closing slides.
- Default slide size: widescreen 16:9 (13.333" × 7.5").

### Image Generation

- Use `gpt-image-2` model via the configured API endpoint.
- Generate one illustration per content slide as a decorative background or section image.
- Prompts must include "no text, no letters, no words" to avoid garbled text in images.
- Images saved as PNG in a `generated_assets/` directory.
- Support base64 and URL response formats.

### Color & Style

- Consistent color scheme throughout (default: blue + gold, configurable).
- Header bar, accent lines, card containers with rounded corners.
- Semi-transparent overlays on cover/closing slides for readability.

## Mandatory Execution Contract

When this skill is triggered, follow this workflow:

### Phase 1: Planning

1. Determine the topic and target slide count.
2. Create an outline with slide titles and key content.
3. Define image generation prompts for each content slide.

### Phase 2: Image Generation

1. Call the image generation API for each slide's illustration.
2. Handle rate limits (429) with exponential backoff (30s, 60s, 90s).
3. Handle transient errors (502/503) with retry.
4. Save all images to `generated_assets/` directory.
5. Log success/failure for each image.

### Phase 3: PPT Construction

1. Create presentation with proper slide dimensions.
2. Build each slide using native PowerPoint objects.
3. Insert generated images at appropriate positions.
4. Apply consistent styling (colors, fonts, spacing).
5. Set Chinese font faces via OOXML `ea` element.

### Phase 4: Output

1. Save the PPTX file.
2. Write a `manifest.json` with image paths and slide info.
3. Report completion with file path and slide count.

## API Configuration

The skill uses these configuration values (set via environment or hardcoded):

```
API_BASE = "https://api.psydo.top/v1"   # or any OpenAI-compatible endpoint
API_KEY  = "<your-api-key>"
MODEL    = "gpt-image-2"                 # image generation model
```

### API Call Format

```python
import requests, base64

resp = requests.post(
    f'{API_BASE}/images/generations',
    headers={
        'Authorization': f'Bearer {API_KEY}',
        'Content-Type': 'application/json',
    },
    json={
        'model': 'gpt-image-2',
        'prompt': '<description>, no text no words no labels',
        'size': '1536x1024',   # landscape for slides
        'n': 1,
    },
    timeout=180,
)
data = resp.json()['data'][0]
img_bytes = base64.b64decode(data['b64_json'])
```

## Helper Functions Reference

The skill provides these reusable building blocks in `scripts/pptx_helpers.py`:

| Function | Purpose |
|----------|---------|
| `cjk(run, ...)` | Set Chinese-compatible font on a text run |
| `rect(slide, ...)` | Add a rectangle shape |
| `rrect(slide, ...)` | Add a rounded rectangle card |
| `tb(slide, ...)` | Add a single-line text box |
| `mtb(slide, ...)` | Add a multi-paragraph text box |
| `img(slide, key, ...)` | Insert a generated image |
| `header(slide, title)` | Add standard page header with accent bar |
| `card(slide, ...)` | Add a styled info card |
| `stat_bar(slide, ...)` | Add a statistics highlight bar |
| `overlay(shape, alpha)` | Apply semi-transparent overlay via OOXML |

## Slide Type Templates

### Cover Slide
- Full-bleed generated image background
- Semi-transparent blue overlay (55% opacity)
- Large title + English subtitle + tagline
- Gold accent divider line

### Content Slide (Standard)
- Light gray or white background
- Header with blue top bar + gold accent line
- Generated image (top or side placement)
- Text content with cards, lists, or descriptions

### Statistics Slide
- Content area with cards showing key numbers
- Bottom stat bar (blue background, gold numbers)

### Timeline Slide
- Generated timeline illustration
- Event cards in grid layout with year + description

### Closing Slide
- Full-bleed campus image with blue overlay (65% opacity)
- School motto + tagline
- Website URL

## Dependencies

```
python-pptx>=0.6.21
Pillow>=9.0
lxml>=4.9
requests>=2.28
```

## Example Usage

```
User: 生成一个北京邮电大学的介绍PPT，20页
Codex: [triggers knight-pptx-generator-skill]
  → Plans 20 slides with outline
  → Generates 19 illustrations via gpt-image-2
  → Builds PPTX with python-pptx
  → Outputs: 北京邮电大学介绍_20页版.pptx
```
