"""
PDF Generator — Converts rendered HTML templates to PDF using Playwright (Chromium).
This produces high-quality PDFs that render Tailwind CSS perfectly.
"""
import os
import sys
import asyncio

from generate_html import load_data, render_template

try:
    from playwright.async_api import async_playwright
    HAS_PLAYWRIGHT = True
except ImportError:
    HAS_PLAYWRIGHT = False


async def _generate_pdf_async(html_string: str, output_path: str):
    """Convert HTML string to PDF using Playwright Chromium."""
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()
        await page.set_content(html_string, wait_until="networkidle")
        # Wait for Tailwind CDN to load
        await page.wait_for_timeout(3000)
        await page.pdf(
            path=output_path,
            format="A4",
            print_background=True,
            margin={
                "top": "0mm",
                "bottom": "0mm",
                "left": "0mm",
                "right": "0mm",
            }
        )
        await browser.close()


def generate_pdf_from_html(html_string: str, output_path: str):
    """Sync wrapper for PDF generation."""
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    asyncio.run(_generate_pdf_async(html_string, output_path))
    print(f"  [PDF]  Generated: {output_path}")


def generate_pdf(template_path: str, data_path: str, output_path: str):
    """Generate PDF from a template + data."""
    data = load_data(data_path)
    rendered = render_template(template_path, data)
    generate_pdf_from_html(rendered, output_path)
    return output_path


def generate_all_pdf(templates_dir: str, data_path: str, output_dir: str):
    """Generate PDF for all templates."""
    if not HAS_PLAYWRIGHT:
        print("\n  [PDF] SKIPPED - Playwright not installed.")
        print("  [PDF] Install with: pip install playwright && python -m playwright install chromium\n")
        return []

    template_files = sorted([
        f for f in os.listdir(templates_dir)
        if f.startswith("template-") and f.endswith(".html")
    ])

    generated = []
    for tpl in template_files:
        tpl_path = os.path.join(templates_dir, tpl)
        out_name = tpl.replace(".html", ".pdf")
        out_path = os.path.join(output_dir, out_name)
        try:
            generate_pdf(tpl_path, data_path, out_path)
            generated.append(out_path)
        except Exception as e:
            print(f"  [PDF] ERROR generating {tpl}: {e}")

    return generated


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    data_path = os.path.join(base_dir, "generator", "sample_data.json")
    output_dir = os.path.join(base_dir, "output")

    print("\n=== Generating PDF Files ===\n")
    generate_all_pdf(base_dir, data_path, output_dir)
    print("\nDone!")
