"""
HTML Generator — Replaces {{placeholders}} in templates with real company data.
"""
import json
import re
import os
import sys


def load_data(json_path: str) -> dict:
    """Load company data from JSON file."""
    with open(json_path, "r", encoding="utf-8") as f:
        return json.load(f)


def render_template(template_path: str, data: dict) -> str:
    """Replace all {{placeholder}} variables in template with data values."""
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()

    def replacer(match):
        key = match.group(1).strip()
        return str(data.get(key, match.group(0)))

    rendered = re.sub(r"\{\{(\s*[\w]+\s*)\}\}", replacer, html)
    return rendered


def generate_html(template_path: str, data_path: str, output_path: str):
    """Generate a complete HTML file from template + data."""
    data = load_data(data_path)
    rendered = render_template(template_path, data)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(rendered)

    print(f"  [HTML] Generated: {output_path}")
    return output_path


def generate_all_html(templates_dir: str, data_path: str, output_dir: str):
    """Generate HTML for all templates."""
    template_files = sorted([
        f for f in os.listdir(templates_dir)
        if f.startswith("template-") and f.endswith(".html")
    ])

    generated = []
    for tpl in template_files:
        tpl_path = os.path.join(templates_dir, tpl)
        out_name = tpl.replace(".html", "-output.html")
        out_path = os.path.join(output_dir, out_name)
        generate_html(tpl_path, data_path, out_path)
        generated.append(out_path)

    return generated


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    data_path = os.path.join(base_dir, "generator", "sample_data.json")
    output_dir = os.path.join(base_dir, "output")

    print("\n=== Generating HTML Files ===\n")
    generate_all_html(base_dir, data_path, output_dir)
    print("\nDone!")
