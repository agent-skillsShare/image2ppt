# Knight PPTX Generator Skill

Generate new PowerPoint presentations from scratch with GPT-generated illustrations.

## What It Does

- Creates professional, editable PPTX files from a topic/outline
- Generates decorative illustrations using `gpt-image-2` API
- Handles Chinese (CJK) text rendering correctly
- Provides consistent styling with blue + gold color scheme
- Supports multiple slide types: cover, content, stats, timeline, closing

## When to Use

| Scenario | Use This Skill? |
|----------|:-:|
| "生成一个北邮介绍PPT" | ✅ |
| "Create a 20-page presentation about AI" | ✅ |
| "Make a company intro deck" | ✅ |
| Convert a screenshot to editable PPT | ❌ Use `knight-imagetopptx-skill` |
| Rebuild image-only PPTX | ❌ Use `knight-imagetopptx-skill` |

## Structure

```
knight-pptx-generator-skill/
├── SKILL.md                    # Skill definition & rules
├── README.md                   # This file
├── agents/
│   └── openai.yaml             # Codex agent config
├── scripts/
│   ├── pptx_helpers.py         # Reusable PPT building helpers
│   └── image_generator.py      # GPT Image2 API wrapper
├── templates/
│   └── example_bupt_20page.py  # Example usage
└── assets/                     # Sample outputs
```

## Quick Start

```python
from scripts.image_generator import configure, generate_batch
from scripts.pptx_helpers import *
from pptx import Presentation

# 1. Configure API
configure(api_key='sk-xxx', api_base='https://api.psydo.top/v1')

# 2. Generate images
prompts = {
    'cover': 'university campus, modern illustration, no text',
    'tech': '5G communication technology, flat style, no text',
}
images = generate_batch(prompts, 'generated_assets/')

# 3. Build PPT
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

slide = prs.slides.add_slide(prs.slide_layouts[6])
header(slide, '标题页')
card(slide, Inches(1), Inches(2), Inches(4), Inches(3), '标题', '内容说明')

prs.save('output.pptx')
```

## Dependencies

```
python-pptx>=0.6.21
Pillow>=9.0
lxml>=4.9
requests>=2.28
```

## API Configuration

| Parameter | Default | Description |
|-----------|---------|-------------|
| `API_BASE` | `https://api.psydo.top/v1` | OpenAI-compatible API endpoint |
| `API_KEY` | — | Your API key |
| `MODEL` | `gpt-image-2` | Image generation model |

## Related Skills

- **knight-imagetopptx-skill**: For converting existing slide images/screenshots into editable PowerPoint files
