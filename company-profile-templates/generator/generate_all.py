"""
Master Generator — Generates ALL outputs (HTML, PDF, PPTX) from company data.

Usage:
    python generate_all.py                          # Use default sample_data.json
    python generate_all.py --data custom_data.json  # Use custom data file
    python generate_all.py --template corporate     # Generate specific template only
    python generate_all.py --format html            # Generate specific format only
"""
import os
import sys
import argparse
import time

from generate_html import generate_all_html, generate_html, load_data, render_template
from generate_pdf import generate_all_pdf
from generate_pptx import generate_all_pptx, generate_pptx, STYLES


def print_banner():
    print("""
================================================================
       COMPANY PROFILE GENERATOR v1.0
       HTML | PDF | PowerPoint
================================================================
    """)


def print_summary(html_files, pdf_files, pptx_files, elapsed):
    print(f"""
================================================================
  GENERATION COMPLETE
----------------------------------------------------------------
  HTML files : {len(html_files):>3} generated
  PDF  files : {len(pdf_files):>3} generated
  PPTX files : {len(pptx_files):>3} generated
  Total time : {elapsed:.1f}s
================================================================
    """)


def main():
    parser = argparse.ArgumentParser(description="Company Profile Generator")
    parser.add_argument("--data", type=str, default=None,
                        help="Path to company data JSON file")
    parser.add_argument("--template", type=str, default=None,
                        choices=["corporate", "construction", "startup", "creative", "minimalist",
                                 "healthcare", "restaurant", "education", "realestate", "technology"],
                        help="Generate specific template only")
    parser.add_argument("--format", type=str, default=None,
                        choices=["html", "pdf", "pptx", "all"],
                        help="Generate specific format only")
    parser.add_argument("--output", type=str, default=None,
                        help="Output directory")

    args = parser.parse_args()

    # Paths
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    generator_dir = os.path.dirname(os.path.abspath(__file__))
    data_path = args.data or os.path.join(generator_dir, "sample_data.json")
    output_dir = args.output or os.path.join(base_dir, "output")

    if not os.path.exists(data_path):
        print(f"ERROR: Data file not found: {data_path}")
        sys.exit(1)

    os.makedirs(output_dir, exist_ok=True)

    print_banner()
    print(f"  Data file : {data_path}")
    print(f"  Output dir: {output_dir}")
    print(f"  Template  : {args.template or 'all'}")
    print(f"  Format    : {args.format or 'all'}")
    print()

    start = time.time()
    gen_format = args.format or "all"

    html_files = []
    pdf_files = []
    pptx_files = []

    # ── HTML ──
    if gen_format in ("html", "all"):
        print("=== Generating HTML Files ===\n")
        if args.template:
            tpl_map = {
                "corporate": "template-1-corporate.html",
                "construction": "template-2-construction.html",
                "startup": "template-3-startup.html",
                "creative": "template-4-creative.html",
                "minimalist": "template-5-minimalist.html",
                "healthcare": "template-6-healthcare.html",
                "restaurant": "template-7-restaurant.html",
                "education": "template-8-education.html",
                "realestate": "template-9-realestate.html",
                "technology": "template-10-technology.html",
            }
            tpl_file = tpl_map[args.template]
            tpl_path = os.path.join(base_dir, tpl_file)
            out_path = os.path.join(output_dir, tpl_file.replace(".html", "-output.html"))
            generate_html(tpl_path, data_path, out_path)
            html_files.append(out_path)
        else:
            html_files = generate_all_html(base_dir, data_path, output_dir)
        print()

    # ── PDF ──
    if gen_format in ("pdf", "all"):
        print("=== Generating PDF Files ===\n")
        if args.template:
            tpl_map = {
                "corporate": "template-1-corporate.html",
                "construction": "template-2-construction.html",
                "startup": "template-3-startup.html",
                "creative": "template-4-creative.html",
                "minimalist": "template-5-minimalist.html",
                "healthcare": "template-6-healthcare.html",
                "restaurant": "template-7-restaurant.html",
                "education": "template-8-education.html",
                "realestate": "template-9-realestate.html",
                "technology": "template-10-technology.html",
            }
            tpl_file = tpl_map[args.template]
            tpl_path = os.path.join(base_dir, tpl_file)
            out_path = os.path.join(output_dir, tpl_file.replace(".html", ".pdf"))
            try:
                from generate_pdf import generate_pdf as gen_pdf
                gen_pdf(tpl_path, data_path, out_path)
                pdf_files.append(out_path)
            except Exception as e:
                print(f"  [PDF] ERROR: {e}")
        else:
            pdf_files = generate_all_pdf(base_dir, data_path, output_dir)
        print()

    # ── PPTX ──
    if gen_format in ("pptx", "all"):
        print("=== Generating PPTX Files ===\n")
        if args.template:
            data = load_data(data_path)
            style_file_map = {
                "corporate": "template-1-corporate.pptx",
                "construction": "template-2-construction.pptx",
                "startup": "template-3-startup.pptx",
                "creative": "template-4-creative.pptx",
                "minimalist": "template-5-minimalist.pptx",
                "healthcare": "template-6-healthcare.pptx",
                "restaurant": "template-7-restaurant.pptx",
                "education": "template-8-education.pptx",
                "realestate": "template-9-realestate.pptx",
                "technology": "template-10-technology.pptx",
            }
            out_path = os.path.join(output_dir, style_file_map[args.template])
            try:
                generate_pptx(data, args.template, out_path)
                pptx_files.append(out_path)
            except Exception as e:
                print(f"  [PPTX] ERROR: {e}")
        else:
            pptx_files = generate_all_pptx(data_path, output_dir)
        print()

    elapsed = time.time() - start
    print_summary(html_files, pdf_files or [], pptx_files, elapsed)


if __name__ == "__main__":
    main()
