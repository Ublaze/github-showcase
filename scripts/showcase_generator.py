"""
Showcase Generator — Creates a styled Word document with social media posts
for LinkedIn and Facebook, including project screenshots.

Usage:
    python showcase_generator.py --project-dir <path> --content <content_file> [--screenshots <path1> <path2> ...]

The content file is a simple text file with sections delimited by markers:
    ===LINKEDIN===
    (linkedin content)
    ===FACEBOOK===
    (facebook content)
    ===VISUAL_TIPS===
    (visual content recommendations)

Requirements:
    pip install python-docx
"""

import argparse
import sys
import re
from pathlib import Path
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Inches, Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
except ImportError:
    print("ERROR: python-docx not installed. Run: pip install python-docx")
    sys.exit(1)


def set_cell_shading(cell, color_hex):
    """Set background color on a table cell."""
    shading = cell._element.get_or_add_tcPr()
    shading_elem = shading.makeelement(
        qn("w:shd"),
        {
            qn("w:val"): "clear",
            qn("w:color"): "auto",
            qn("w:fill"): color_hex,
        },
    )
    shading.append(shading_elem)


def add_styled_heading(doc, text, level=1):
    """Add a heading with custom styling."""
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.color.rgb = RGBColor(0x0A, 0x66, 0xC2)  # LinkedIn blue
    return heading


def add_content_box(doc, title, content, border_color="0A66C2"):
    """Add content inside a styled single-cell table (acts as a box)."""
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"

    cell = table.cell(0, 0)
    set_cell_shading(cell, "F8F9FA")

    # Title paragraph
    title_para = cell.paragraphs[0]
    title_run = title_para.add_run(title)
    title_run.bold = True
    title_run.font.size = Pt(13)
    title_run.font.color.rgb = RGBColor(0x0A, 0x66, 0xC2)
    title_para.space_after = Pt(8)

    # Content — split by lines, preserve formatting
    for line in content.split("\n"):
        para = cell.add_paragraph()
        para.space_after = Pt(2)
        para.space_before = Pt(2)
        run = para.add_run(line)
        run.font.size = Pt(11)
        run.font.name = "Calibri"

    # Add some bottom padding
    spacer = cell.add_paragraph()
    spacer.space_after = Pt(0)
    spacer.space_before = Pt(0)

    doc.add_paragraph()  # spacing after box


def add_screenshots_section(doc, screenshot_paths, project_name):
    """Add screenshots to the document."""
    if not screenshot_paths:
        return

    add_styled_heading(doc, "\U0001f4f8 Screenshots & Visuals", level=2)

    note = doc.add_paragraph()
    note_run = note.add_run(
        "Attach these images when posting on LinkedIn/Facebook for maximum engagement. "
        "Posts with visuals get 2-3x more interaction."
    )
    note_run.font.size = Pt(10)
    note_run.italic = True
    note_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
    note.space_after = Pt(12)

    for img_path in screenshot_paths:
        path = Path(img_path)
        if path.exists() and path.suffix.lower() in (
            ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"
        ):
            try:
                caption = doc.add_paragraph()
                caption_run = caption.add_run(f"\U0001f4f7 {path.name}")
                caption_run.bold = True
                caption_run.font.size = Pt(10)

                doc.add_picture(str(path), width=Inches(5.5))

                last_paragraph = doc.paragraphs[-1]
                last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                last_paragraph.space_after = Pt(16)
            except Exception as e:
                err = doc.add_paragraph()
                err_run = err.add_run(f"\u26a0\ufe0f Could not embed {path.name}: {e}")
                err_run.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
        else:
            err = doc.add_paragraph()
            err_run = err.add_run(f"\u26a0\ufe0f File not found or unsupported format: {img_path}")
            err_run.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)


def generate_showcase_doc(
    project_dir,
    project_name,
    linkedin_content,
    facebook_content,
    visual_tips,
    screenshot_paths=None,
    github_url=None,
):
    """Generate the full Word document."""
    doc = Document()

    # -- Page setup --
    section = doc.sections[0]
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    # -- Title --
    title = doc.add_heading(f"{project_name} \u2014 Social Media Showcase", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

    # -- Subtitle / metadata --
    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta_run = meta.add_run(
        f"Generated on {datetime.now().strftime('%B %d, %Y at %I:%M %p')}"
    )
    meta_run.font.size = Pt(10)
    meta_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    meta_run.italic = True

    if github_url:
        link_para = doc.add_paragraph()
        link_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        link_run = link_para.add_run(f"\U0001f517 {github_url}")
        link_run.font.size = Pt(10)
        link_run.font.color.rgb = RGBColor(0x0A, 0x66, 0xC2)

    doc.add_paragraph()  # spacer

    # -- Instructions box --
    instructions = (
        "HOW TO USE THIS DOCUMENT\n"
        "1. Pick the platform section below (LinkedIn or Facebook)\n"
        "2. Copy the entire text content from inside the box\n"
        "3. Paste directly into your post composer\n"
        "4. Attach the screenshots from the section below (or from your project's assets folder)\n"
        "5. Post! \U0001f680"
    )
    add_content_box(doc, "\U0001f4cb Quick Guide", instructions, "28A745")

    # -- LinkedIn Section --
    add_styled_heading(doc, "LinkedIn Post", level=1)

    tips_li = doc.add_paragraph()
    tips_li_run = tips_li.add_run(
        "\U0001f4a1 Tip: On LinkedIn, put the GitHub link in your FIRST COMMENT instead of the post body \u2014 "
        "LinkedIn suppresses posts with external links. Copy the post text below, then add the link as a comment."
    )
    tips_li_run.font.size = Pt(9)
    tips_li_run.italic = True
    tips_li_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    tips_li.space_after = Pt(8)

    add_content_box(doc, "\U0001f4dd Copy this content:", linkedin_content)

    # -- Facebook Section --
    add_styled_heading(doc, "Facebook Post", level=1)

    tips_fb = doc.add_paragraph()
    tips_fb_run = tips_fb.add_run(
        "\U0001f4a1 Tip: Facebook favors visual content. Attach 2-3 screenshots or a short demo video "
        "for best reach. The link can go directly in the post body."
    )
    tips_fb_run.font.size = Pt(9)
    tips_fb_run.italic = True
    tips_fb_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    tips_fb.space_after = Pt(8)

    add_content_box(doc, "\U0001f4dd Copy this content:", facebook_content)

    # -- Screenshots --
    if screenshot_paths:
        add_screenshots_section(doc, screenshot_paths, project_name)

    # -- Visual Tips --
    if visual_tips:
        add_styled_heading(doc, "\U0001f3a8 Visual Content Recommendations", level=1)
        for line in visual_tips.split("\n"):
            para = doc.add_paragraph(line)
            para.space_after = Pt(2)
            for run in para.runs:
                run.font.size = Pt(10)

    # -- Save --
    output_dir = Path(project_dir) / "social-media-posts"
    output_dir.mkdir(exist_ok=True)

    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = f"{project_name}_Showcase_{date_str}.docx"
    output_path = output_dir / filename

    doc.save(str(output_path))
    return str(output_path)


def parse_content_file(content_path):
    """Parse the content file with ===SECTION=== delimiters."""
    text = Path(content_path).read_text(encoding="utf-8")

    sections = {}
    current_section = None
    current_lines = []

    for line in text.split("\n"):
        marker = re.match(r"^===(\w+)===$", line.strip())
        if marker:
            if current_section:
                sections[current_section] = "\n".join(current_lines).strip()
            current_section = marker.group(1).upper()
            current_lines = []
        else:
            current_lines.append(line)

    if current_section:
        sections[current_section] = "\n".join(current_lines).strip()

    return sections


def main():
    parser = argparse.ArgumentParser(description="Generate social media showcase Word document")
    parser.add_argument("--project-dir", required=True, help="Path to the project directory")
    parser.add_argument("--project-name", required=True, help="Project display name")
    parser.add_argument("--content", required=True, help="Path to content file with sections")
    parser.add_argument("--screenshots", nargs="*", default=[], help="Paths to screenshot images")
    parser.add_argument("--github-url", default=None, help="GitHub repository URL")

    args = parser.parse_args()

    sections = parse_content_file(args.content)

    output_path = generate_showcase_doc(
        project_dir=args.project_dir,
        project_name=args.project_name,
        linkedin_content=sections.get("LINKEDIN", "(No LinkedIn content provided)"),
        facebook_content=sections.get("FACEBOOK", "(No Facebook content provided)"),
        visual_tips=sections.get("VISUAL_TIPS", ""),
        screenshot_paths=args.screenshots,
        github_url=args.github_url,
    )

    print(f"SUCCESS:{output_path}")


if __name__ == "__main__":
    main()
