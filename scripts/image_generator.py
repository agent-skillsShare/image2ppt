#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate images via GPT Image2 API with retry and rate-limit handling.

Configuration:
    Set API_KEY and API_BASE before calling generate_image().
    Default endpoint: https://api.psydo.top/v1
    Default model: gpt-image-2
"""

from __future__ import annotations
import time
import base64
import requests
from pathlib import Path

# ── Configuration ──
API_KEY = ''  # Must be set before use
API_BASE = 'https://api.psydo.top/v1'
MODEL = 'gpt-image-2'
DEFAULT_SIZE = '1536x1024'  # Landscape for slides
MAX_RETRIES = 5
TIMEOUT = 180


def configure(api_key: str, api_base: str = None, model: str = None):
    """Configure the image generator.

    Args:
        api_key: API key for authentication
        api_base: API base URL (optional, default: https://api.psydo.top/v1)
        model: Image generation model name (optional, default: gpt-image-2)
    """
    global API_KEY, API_BASE, MODEL
    API_KEY = api_key
    if api_base:
        API_BASE = api_base
    if model:
        MODEL = model


def generate_image(
    prompt: str,
    output_path: str | Path,
    size: str = None,
    max_retries: int = None,
) -> Path | None:
    """Generate an image using GPT Image2 API and save to disk.

    Args:
        prompt: Image description (Chinese or English).
               Add 'no text, no words, no labels' to avoid garbled text.
        output_path: Where to save the PNG file.
        size: Image size ('1024x1024', '1536x1024', '1024x1536').
        max_retries: Max retry attempts for rate limits.

    Returns:
        Path to saved image, or None on failure.
    """
    if not API_KEY:
        raise ValueError('API_KEY not set. Call configure() first.')

    out = Path(output_path)
    if out.exists():
        print(f'  [skip] {out.name} already exists')
        return out

    if size is None:
        size = DEFAULT_SIZE
    if max_retries is None:
        max_retries = MAX_RETRIES

    headers = {
        'Authorization': f'Bearer {API_KEY}',
        'Content-Type': 'application/json',
    }

    print(f'  [gen] {out.stem} ...')

    for attempt in range(max_retries):
        try:
            resp = requests.post(
                f'{API_BASE}/images/generations',
                headers=headers,
                json={
                    'model': MODEL,
                    'prompt': prompt,
                    'size': size,
                    'n': 1,
                },
                timeout=TIMEOUT,
            )

            if resp.status_code == 429:
                wait = min(30 * (attempt + 1), 120)
                print(f'  [rate-limit] 429 on attempt {attempt + 1}, waiting {wait}s ...')
                time.sleep(wait)
                continue

            if resp.status_code in (502, 503):
                wait = min(15 * (attempt + 1), 60)
                print(f'  [server-error] {resp.status_code}, retrying in {wait}s ...')
                time.sleep(wait)
                continue

            resp.raise_for_status()

            data = resp.json()['data'][0]
            if 'b64_json' in data:
                img_bytes = base64.b64decode(data['b64_json'])
            elif 'url' in data:
                img_bytes = requests.get(data['url'], timeout=60).content
            else:
                print(f'  [err] No image data in response for {out.stem}')
                return None

            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_bytes(img_bytes)
            print(f'  [ok] {out.name} ({len(img_bytes):,} bytes)')
            return out

        except requests.exceptions.HTTPError as e:
            if '429' in str(e) and attempt < max_retries - 1:
                wait = min(30 * (attempt + 1), 120)
                print(f'  [rate-limit] {e}, waiting {wait}s ...')
                time.sleep(wait)
                continue
            print(f'  [err] {out.stem}: {e}')
            return None
        except Exception as e:
            print(f'  [err] {out.stem}: {e}')
            return None

    print(f'  [err] {out.stem}: max retries exceeded')
    return None


def generate_batch(
    prompts: dict[str, str],
    output_dir: str | Path,
    size: str = None,
    delay: float = 3.0,
) -> dict[str, Path]:
    """Generate multiple images from a prompt dictionary.

    Args:
        prompts: Dict mapping name -> prompt text.
        output_dir: Directory to save images.
        size: Image size for all images.
        delay: Seconds to wait between API calls.

    Returns:
        Dict mapping name -> Path for successfully generated images.
    """
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    results = {}
    total = len(prompts)
    print(f'=== Generating {total} images ===')

    for i, (name, prompt) in enumerate(prompts.items(), 1):
        print(f'[{i}/{total}]', end='')
        result = generate_image(prompt, out_dir / f'{name}.png', size=size)
        if result:
            results[name] = result
        if i < total:
            time.sleep(delay)

    print(f'\nGenerated {len(results)}/{total} images')
    return results
