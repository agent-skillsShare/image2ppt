#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Example: Generate a 20-page BUPT introduction PPT.

This demonstrates how to use the knight-pptx-generator-skill to create
a complete presentation from scratch with GPT-generated illustrations.

Usage:
    python example_bupt_20page.py

Requirements:
    pip install python-pptx Pillow lxml requests
"""

# This is a reference template. For the actual implementation,
# see the gen_20page_ppt.py script in the project directory.
# The skill's core helpers are in scripts/pptx_helpers.py and
# scripts/image_generator.py.

print("See gen_20page_ppt.py for the full 20-page BUPT PPT implementation.")
print("This template demonstrates the skill's usage pattern:")
print()
print("1. Import helpers:")
print("   from scripts.pptx_helpers import *")
print("   from scripts.image_generator import configure, generate_batch")
print()
print("2. Configure API:")
print("   configure(api_key='your-key', api_base='https://api.psydo.top/v1')")
print()
print("3. Define prompts and generate images:")
print("   prompts = {'cover': 'campus entrance illustration...', ...}")
print("   images = generate_batch(prompts, 'generated_assets/')")
print()
print("4. Build slides:")
print("   prs = Presentation()")
print("   prs.slide_width = Inches(13.333)")
print("   prs.slide_height = Inches(7.5)")
print("   # ... add slides using helper functions ...")
print("   prs.save('output.pptx')")
