#!/usr/bin/env python3
"""
html_to_pptx.py — Преобразует HTML-презентацию (1280x720) в .pptx без искажения вёрстки.
Поддерживает запуск из исходников и из автономного бинарника PyInstaller.
"""

import asyncio
import json
import os
import re
import sys
from pathlib import Path
from playwright.async_api import async_playwright
from pptx import Presentation
from pptx.util import Inches


def resource_root() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def configure_playwright_browser() -> None:
    bundled = resource_root() / "ms-playwright"
    if bundled.exists():
        os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(bundled)


def make_safe_pptx_name(topic: str, max_len: int = 120) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', " ", topic or "")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if not cleaned:
        cleaned = "presentation"
    return f"{cleaned[:max_len].strip()}.pptx"


def resolve_topic(
    explicit_topic: str | None = None,
    content_json_path: str = "last_content.json",
    html_path: str = "presentation_ready.html",
) -> str:
    if explicit_topic and explicit_topic.strip():
        return explicit_topic.strip()

    json_file = Path(content_json_path)
    if json_file.exists():
        try:
            payload = json.loads(json_file.read_text(encoding="utf-8"))
            for key in ("topic", "main_title", "footer_title"):
                val = payload.get(key)
                if isinstance(val, str) and val.strip():
                    return val.strip()
        except Exception:
            pass

    html_file = Path(html_path)
    if html_file.exists():
        try:
            from bs4 import BeautifulSoup

            soup = BeautifulSoup(html_file.read_text(encoding="utf-8"), "html.parser")
            el = soup.select_one('[data-field="main_title"]') or soup.select_one(
                '[data-field="footer_title"]'
            )
            if el and el.get_text(strip=True):
                return el.get_text(strip=True)
        except Exception:
            pass

    return "presentation"


async def _render_slides_to_pngs(
    html_file: Path,
    work_dir: Path,
    scale: float = 1.5,
) -> list[Path]:
    configure_playwright_browser()
    work_dir.mkdir(parents=True, exist_ok=True)
    png_paths: list[Path] = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(args=["--no-sandbox", "--disable-dev-shm-usage"])
        page = await browser.new_page(
            viewport={"width": 1440, "height": 900},
            device_scale_factor=scale,
        )
        await page.goto(html_file.resolve().as_uri(), wait_until="networkidle")
        await page.evaluate("document.fonts.ready")

        slides = page.locator("section.slide")
        count = await slides.count()
        if count == 0:
            slides = page.locator(".slide")
            count = await slides.count()

        for idx in range(count):
            out_png = work_dir / f"slide_{idx + 1:02d}.png"
            await slides.nth(idx).screenshot(path=str(out_png))
            png_paths.append(out_png)

        await browser.close()

    return png_paths


def convert_html_to_pptx(
    html_path: str = "presentation_ready.html",
    topic: str | None = None,
    content_json_path: str = "last_content.json",
    output_dir: str = ".",
    scale: float = 1.5,
) -> Path:
    src_html = Path(html_path)
    if not src_html.exists():
        raise FileNotFoundError(f"Не найден HTML-файл: {src_html}")

    resolved_topic = resolve_topic(
        explicit_topic=topic,
        content_json_path=content_json_path,
        html_path=str(src_html),
    )
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    tmp_dir = out_dir / "_pptx_render_tmp"

    png_files = asyncio.run(_render_slides_to_pngs(src_html, tmp_dir, scale=scale))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for png_file in png_files:
        slide = prs.slides.add_slide(blank_layout)
        slide.shapes.add_picture(
            str(png_file),
            Inches(0),
            Inches(0),
            width=prs.slide_width,
            height=prs.slide_height,
        )

    out_pptx = out_dir / make_safe_pptx_name(resolved_topic)
    prs.save(str(out_pptx))

    for png_file in png_files:
        png_file.unlink(missing_ok=True)
    if tmp_dir.exists():
        tmp_dir.rmdir()

    return out_pptx


def main() -> None:
    html_arg = "presentation_ready.html"
    topic_arg: str | None = None
    args = sys.argv[1:]
    if len(args) >= 1 and args[0].strip():
        html_arg = args[0].strip()
    if len(args) >= 2 and args[1].strip():
        topic_arg = args[1].strip()

    result = convert_html_to_pptx(html_path=html_arg, topic=topic_arg)
    print(f"[OK] Готово: {result}")


if __name__ == "__main__":
    main()
