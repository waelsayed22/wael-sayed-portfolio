"""Generate multi-style ATS-compliant DOCX and PDF resumes from src/data/resume_data.json."""

from __future__ import annotations

import html
import json
import re
import shutil
import unicodedata
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from playwright.sync_api import sync_playwright

ROOT_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = ROOT_DIR / "src" / "data" / "resume_data.json"
OUTPUT_DIR = ROOT_DIR / "output"
PUBLIC_DOWNLOADS_DIR = ROOT_DIR / "public" / "downloads"

CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]")

VARIANTS: list[dict[str, Any]] = [
    {
        "slug": "Wael_Sayed_ATS_Alignerr",
        "track": "alignerr",
        "style": "ats",
        "label": "ATS / Alignerr Standard",
        "subtitle": "AI Evaluation • Vibe Coding • Data & Excel Analytics • Arabic/English Bilingual",
        "accent_hex": "#111827",
        "secondary_hex": "#374151",
        "tint_hex": "#F3F4F6",
        "font_family": "'Calibri', 'Segoe UI', Arial, sans-serif",
        "docx_font": "Calibri",
        "max_projects": 6,
    },
    {
        "slug": "Wael_Sayed_Corporate_Executive",
        "track": "corporate",
        "style": "corporate",
        "label": "Corporate & Executive",
        "subtitle": "Public Health Operations • HR Coordination • Excel & Data Reporting",
        "accent_hex": "#1E3A5F",
        "secondary_hex": "#475569",
        "tint_hex": "#EFF6FF",
        "font_family": "'Georgia', 'Segoe UI', serif",
        "docx_font": "Calibri",
        "max_projects": 5,
    },
    {
        "slug": "Wael_Sayed_Modern_Tech",
        "track": "tech",
        "style": "tech",
        "label": "Modern Tech & Vibe Coding",
        "subtitle": "AI-Assisted Full-Stack Developer • React / TypeScript / PWA • Data Tooling",
        "accent_hex": "#0F766E",
        "secondary_hex": "#334155",
        "tint_hex": "#F0FDFA",
        "font_family": "'Segoe UI', 'Inter', Arial, sans-serif",
        "docx_font": "Segoe UI",
        "max_projects": 7,
    },
    {
        "slug": "Wael_Sayed_Bilingual_Creative",
        "track": "creative",
        "style": "creative",
        "label": "Creative & Bilingual Specialist",
        "subtitle": "Arabic (Native) / English (C1) Writer • EdTech Builder • Prompt & Visual Design",
        "accent_hex": "#4338CA",
        "secondary_hex": "#4B5563",
        "tint_hex": "#EEF2FF",
        "font_family": "'Segoe UI', 'Calibri', Arial, sans-serif",
        "docx_font": "Segoe UI",
        "max_projects": 6,
    },
]


def clean_text(value: str) -> str:
    """Normalize text via NFKC and strip XML-invalid control characters."""
    normalized = unicodedata.normalize("NFKC", value or "")
    return CONTROL_CHAR_RE.sub("", normalized).strip()


def hex_to_rgb(hex_color: str) -> RGBColor:
    """Convert a #RRGGBB string to python-docx RGBColor."""
    stripped = hex_color.lstrip("#")
    return RGBColor(int(stripped[0:2], 16), int(stripped[2:4], 16), int(stripped[4:6], 16))


def set_run_fonts(run: Any, font_name: str) -> None:
    """Configure Western, East Asian, and Complex Script font fallbacks."""
    run.font.name = font_name
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), font_name)
    rfonts.set(qn("w:hAnsi"), font_name)
    rfonts.set(qn("w:cs"), "Segoe UI")
    rfonts.set(qn("w:eastAsia"), font_name)


def add_bottom_border(paragraph: Any, color_hex: str, size: str = "6") -> None:
    """Add a crisp bottom rule under a section heading paragraph."""
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color_hex.lstrip("#"))
    pbdr.append(bottom)
    ppr.append(pbdr)


def add_hyperlink(paragraph: Any, url: str, text: str, font_name: str, font_size: float, color_hex: str) -> None:
    """Insert a real clickable hyperlink into a python-docx paragraph."""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")

    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), font_name)
    rfonts.set(qn("w:hAnsi"), font_name)
    rfonts.set(qn("w:cs"), "Segoe UI")
    rpr.append(rfonts)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rpr.append(sz)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), color_hex.lstrip("#"))
    rpr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    rpr.append(underline)

    new_run.append(rpr)
    t = OxmlElement("w:t")
    t.text = clean_text(text)
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def select_projects(data: dict[str, Any], variant: dict[str, Any]) -> list[dict[str, Any]]:
    """Order and cap projects appropriately per track."""
    projects = list(data["projects"])
    track = variant["track"]
    if track == "corporate":
        priority = ["measles-stock-manager", "davy-drivers-command-center", "wall-of-thoughts", "swiss-army-knife-deutsch", "trail-mark"]
    elif track == "creative":
        priority = ["wall-of-thoughts", "swiss-army-knife-deutsch", "echtdeutsch", "deutsch-lesen", "adjektivdeklination", "de-nationaliten", "measles-stock-manager"]
    elif track == "tech":
        priority = ["measles-stock-manager", "davy-drivers-command-center", "swiss-army-knife-deutsch", "wall-of-thoughts", "echtdeutsch", "adjektivdeklination", "trail-mark"]
    else:
        priority = ["measles-stock-manager", "davy-drivers-command-center", "swiss-army-knife-deutsch", "wall-of-thoughts", "echtdeutsch", "adjektivdeklination"]

    by_id = {p["id"]: p for p in projects}
    ordered = [by_id[pid] for pid in priority if pid in by_id]
    for p in projects:
        if p not in ordered:
            ordered.append(p)
    return ordered[: variant["max_projects"]]


def build_contact_items(identity: dict[str, Any]) -> list[tuple[str, str | None]]:
    """Return display contact items with optional hyperlink targets."""
    items: list[tuple[str, str | None]] = [
        (clean_text(identity["location"]), None),
    ]
    if identity.get("phone"):
        phone = clean_text(identity["phone"])
        items.append((phone, f"tel:{re.sub(r'[^+0-9]', '', phone)}"))
    items.append((clean_text(identity["email"]), f"mailto:{clean_text(identity['email'])}"))
    if identity.get("linkedin"):
        url = clean_text(identity["linkedin"])
        items.append((url.replace("https://", "").replace("http://", ""), url))
    if identity.get("github"):
        url = clean_text(identity["github"])
        items.append((url.replace("https://", "").replace("http://", ""), url))
    return items


def generate_docx(data: dict[str, Any], variant: dict[str, Any], out_path: Path) -> None:
    """Create a clean, ATS-safe DOCX file for the given resume variant."""
    doc = Document()
    font_name = variant["docx_font"]
    accent = hex_to_rgb(variant["accent_hex"])
    muted = hex_to_rgb(variant["secondary_hex"])
    body_color = RGBColor(0x1F, 0x29, 0x37)

    for section in doc.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = body_color

    def add_section_heading(title: str) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(clean_text(title.upper()))
        set_run_fonts(r, font_name)
        r.bold = True
        r.font.size = Pt(10.5)
        r.font.color.rgb = accent
        add_bottom_border(p, variant["accent_hex"], size="6")

    identity = data["identity"]

    # Header: Name
    p_name = doc.add_paragraph()
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    if variant["style"] in ("corporate", "creative"):
        p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_name = p_name.add_run(clean_text(identity["name"]))
    set_run_fonts(r_name, font_name)
    r_name.bold = True
    r_name.font.size = Pt(20)
    r_name.font.color.rgb = accent

    # Headline
    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(3)
    if variant["style"] in ("corporate", "creative"):
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(clean_text(variant["subtitle"]))
    set_run_fonts(r_sub, font_name)
    r_sub.bold = True
    r_sub.font.size = Pt(10)
    r_sub.font.color.rgb = muted

    # Contact line
    p_contact = doc.add_paragraph()
    p_contact.paragraph_format.space_before = Pt(0)
    p_contact.paragraph_format.space_after = Pt(4)
    if variant["style"] in ("corporate", "creative"):
        p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
    contacts = build_contact_items(identity)
    for idx, (label, link) in enumerate(contacts):
        if idx > 0:
            sep = p_contact.add_run("  |  ")
            set_run_fonts(sep, font_name)
            sep.font.size = Pt(9.5)
            sep.font.color.rgb = muted
        if link:
            add_hyperlink(p_contact, link, label, font_name, 9.5, variant["accent_hex"])
        else:
            r_c = p_contact.add_run(label)
            set_run_fonts(r_c, font_name)
            r_c.font.size = Pt(9.5)
            r_c.font.color.rgb = body_color

    # Summary
    add_section_heading("Professional Summary")
    p_sum = doc.add_paragraph()
    p_sum.paragraph_format.space_before = Pt(1)
    p_sum.paragraph_format.space_after = Pt(3)
    p_sum.paragraph_format.line_spacing = 1.15
    r_sum = p_sum.add_run(clean_text(data["summaries"][variant["track"]]))
    set_run_fonts(r_sum, font_name)
    r_sum.font.size = Pt(9.8)

    # Core Competencies
    add_section_heading("Core Competencies & Technical Skills")
    for grp in data["skillGroups"]:
        p_sk = doc.add_paragraph()
        p_sk.paragraph_format.space_before = Pt(1)
        p_sk.paragraph_format.space_after = Pt(2)
        p_sk.paragraph_format.line_spacing = 1.12
        r_cat = p_sk.add_run(clean_text(f"{grp['category']}: "))
        set_run_fonts(r_cat, font_name)
        r_cat.bold = True
        r_cat.font.size = Pt(9.5)
        r_cat.font.color.rgb = accent
        r_vals = p_sk.add_run(clean_text(" • ".join(grp["skills"])))
        set_run_fonts(r_vals, font_name)
        r_vals.font.size = Pt(9.5)

    # Experience
    add_section_heading("Professional Experience")
    for exp in data["experience"]:
        p_role = doc.add_paragraph()
        p_role.paragraph_format.space_before = Pt(4)
        p_role.paragraph_format.space_after = Pt(1)
        p_role.paragraph_format.keep_with_next = True

        r_role = p_role.add_run(clean_text(exp["role"]))
        set_run_fonts(r_role, font_name)
        r_role.bold = True
        r_role.font.size = Pt(10.2)
        r_role.font.color.rgb = accent

        p_meta = doc.add_paragraph()
        p_meta.paragraph_format.space_before = Pt(0)
        p_meta.paragraph_format.space_after = Pt(2)
        p_meta.paragraph_format.keep_with_next = True
        r_meta = p_meta.add_run(clean_text(f"{exp['organization']}  |  {exp['location']}  |  {exp['period']}"))
        set_run_fonts(r_meta, font_name)
        r_meta.italic = True
        r_meta.font.size = Pt(9.3)
        r_meta.font.color.rgb = muted

        for bullet in exp["bullets"]:
            p_b = doc.add_paragraph()
            p_b.paragraph_format.left_indent = Inches(0.2)
            p_b.paragraph_format.first_line_indent = Inches(-0.14)
            p_b.paragraph_format.space_before = Pt(0)
            p_b.paragraph_format.space_after = Pt(2)
            p_b.paragraph_format.line_spacing = 1.12
            rb = p_b.add_run(f"• {clean_text(bullet)}")
            set_run_fonts(rb, font_name)
            rb.font.size = Pt(9.6)

    # Selected Projects
    add_section_heading("Selected Projects & Deployed Web Applications")
    for proj in select_projects(data, variant):
        p_pr = doc.add_paragraph()
        p_pr.paragraph_format.space_before = Pt(3)
        p_pr.paragraph_format.space_after = Pt(1)
        p_pr.paragraph_format.keep_with_next = True

        r_pn = p_pr.add_run(clean_text(proj["name"]))
        set_run_fonts(r_pn, font_name)
        r_pn.bold = True
        r_pn.font.size = Pt(9.8)
        r_pn.font.color.rgb = accent

        r_pc = p_pr.add_run(clean_text(f"  [{proj['category']}]"))
        set_run_fonts(r_pc, font_name)
        r_pc.font.size = Pt(9)
        r_pc.font.color.rgb = muted

        if proj.get("url"):
            r_sp = p_pr.add_run("  —  ")
            set_run_fonts(r_sp, font_name)
            r_sp.font.size = Pt(9)
            add_hyperlink(p_pr, proj["url"], proj["url"], font_name, 9.0, variant["accent_hex"])

        p_pd = doc.add_paragraph()
        p_pd.paragraph_format.left_indent = Inches(0.16)
        p_pd.paragraph_format.space_before = Pt(0)
        p_pd.paragraph_format.space_after = Pt(2)
        p_pd.paragraph_format.line_spacing = 1.12
        r_pd = p_pd.add_run(clean_text(f"{proj['summary']} Stack: {', '.join(proj['stack'])}."))
        set_run_fonts(r_pd, font_name)
        r_pd.font.size = Pt(9.4)

    # Education
    add_section_heading("Education")
    for edu in data["education"]:
        p_ed = doc.add_paragraph()
        p_ed.paragraph_format.space_before = Pt(1)
        p_ed.paragraph_format.space_after = Pt(2)
        r_e1 = p_ed.add_run(clean_text(f"{edu['degree']} — "))
        set_run_fonts(r_e1, font_name)
        r_e1.bold = True
        r_e1.font.size = Pt(9.8)
        r_e2 = p_ed.add_run(clean_text(f"{edu['institution']}, {edu['location']} ({edu['year']})"))
        set_run_fonts(r_e2, font_name)
        r_e2.font.size = Pt(9.8)

    # Certifications & Courses
    add_section_heading("Courses, Certifications & Applied Proficiencies")
    for cert in data["certifications"]:
        p_ce = doc.add_paragraph()
        p_ce.paragraph_format.left_indent = Inches(0.2)
        p_ce.paragraph_format.first_line_indent = Inches(-0.14)
        p_ce.paragraph_format.space_before = Pt(0)
        p_ce.paragraph_format.space_after = Pt(1.5)
        r_c = p_ce.add_run(clean_text(f"• {cert['title']} — {cert['issuer']} ({cert['year']})"))
        set_run_fonts(r_c, font_name)
        r_c.font.size = Pt(9.5)

    # Languages
    add_section_heading("Languages")
    p_lg = doc.add_paragraph()
    p_lg.paragraph_format.space_before = Pt(1)
    p_lg.paragraph_format.space_after = Pt(2)
    lang_text = "   |   ".join(clean_text(f"{l['name']}: {l['level']}") for l in data["languages"])
    r_lg = p_lg.add_run(lang_text)
    set_run_fonts(r_lg, font_name)
    r_lg.font.size = Pt(9.8)
    r_lg.bold = True

    doc.save(str(out_path))


def render_resume_html(data: dict[str, Any], variant: dict[str, Any]) -> str:
    """Build crisp, style-distinct HTML for PDF rendering via Chromium."""
    identity = data["identity"]
    esc = html.escape
    contacts_html = []
    for label, link in build_contact_items(identity):
        if link:
            contacts_html.append(f'<a href="{esc(link)}">{esc(label)}</a>')
        else:
            contacts_html.append(f"<span>{esc(label)}</span>")

    skills_html = "\n".join(
        f"""
        <div class="skill-row">
          <span class="skill-cat">{esc(clean_text(g['category']))}:</span>
          <span class="skill-items">{esc(clean_text(' • '.join(g['skills'])))}</span>
        </div>
        """
        for g in data["skillGroups"]
    )

    tech_pills_html = "\n".join(
        f"""
        <div class="skill-card">
          <div class="skill-card-title">{esc(clean_text(g['category']))}</div>
          <div class="pill-wrap">{''.join(f'<span class="pill">{esc(clean_text(s))}</span>' for s in g['skills'])}</div>
        </div>
        """
        for g in data["skillGroups"]
    )

    exp_html = "\n".join(
        f"""
        <article class="entry">
          <div class="entry-head">
            <div>
              <div class="entry-title">{esc(clean_text(e['role']))}</div>
              <div class="entry-org">{esc(clean_text(e['organization']))} • {esc(clean_text(e['location']))}</div>
            </div>
            <div class="entry-period">{esc(clean_text(e['period']))}</div>
          </div>
          <ul>
            {''.join(f'<li>{esc(clean_text(b))}</li>' for b in e['bullets'])}
          </ul>
        </article>
        """
        for e in data["experience"]
    )

    projs_html = "\n".join(
        f"""
        <article class="project-item">
          <div class="project-head">
            <span class="project-name">{esc(clean_text(p['name']))}</span>
            <span class="project-cat">{esc(clean_text(p['category']))}</span>
            {f'<a class="project-url" href="{esc(p["url"])}">{esc(p["url"].replace("https://", ""))}</a>' if p.get("url") else '<span class="project-local">Local / Offline Build</span>'}
          </div>
          <p class="project-desc">{esc(clean_text(p['summary']))}</p>
          <div class="project-stack">Stack: {esc(clean_text(', '.join(p['stack'])))}</div>
        </article>
        """
        for p in select_projects(data, variant)
    )

    edu_html = "\n".join(
        f"""
        <div class="edu-row">
          <strong>{esc(clean_text(ed['degree']))}</strong> — {esc(clean_text(ed['institution']))}, {esc(clean_text(ed['location']))} ({esc(clean_text(ed['year']))})
        </div>
        """
        for ed in data["education"]
    )

    certs_html = "\n".join(
        f"<li><strong>{esc(clean_text(c['title']))}</strong> — {esc(clean_text(c['issuer']))} ({esc(clean_text(c['year']))})</li>"
        for c in data["certifications"]
    )

    langs_html = " &nbsp;|&nbsp; ".join(
        f"<strong>{esc(clean_text(l['name']))}:</strong> {esc(clean_text(l['level']))}"
        for l in data["languages"]
    )

    is_centered = variant["style"] in ("corporate", "creative")
    is_tech_banner = variant["style"] == "tech"
    skills_block = tech_pills_html if variant["style"] in ("tech", "creative") else skills_html

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: A4;
    margin: 12mm 13mm 12mm 13mm;
  }}
  * {{
    box-sizing: border-box;
  }}
  body {{
    margin: 0;
    padding: 0;
    color: #1f2937;
    font-family: {variant['font_family']};
    font-size: 9.7pt;
    line-height: 1.38;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  a {{
    color: {variant['accent_hex']};
    text-decoration: none;
  }}
  a:hover {{
    text-decoration: underline;
  }}
  .header {{
    {'text-align: center;' if is_centered else 'text-align: left;'}
    {'background: ' + variant['tint_hex'] + '; padding: 12px 14px; border-left: 4px solid ' + variant['accent_hex'] + '; border-radius: 6px;' if is_tech_banner else 'padding-bottom: 8px; border-bottom: 2px solid ' + variant['accent_hex'] + ';'}
    margin-bottom: 10px;
  }}
  .name {{
    font-size: 20pt;
    font-weight: 800;
    color: {variant['accent_hex']};
    letter-spacing: -0.02em;
    margin: 0;
  }}
  .subtitle {{
    font-size: 9.8pt;
    font-weight: 600;
    color: {variant['secondary_hex']};
    margin: 3px 0 6px 0;
  }}
  .contact {{
    font-size: 9pt;
    color: #374151;
    display: flex;
    flex-wrap: wrap;
    gap: 6px 12px;
    {'justify-content: center;' if is_centered else 'justify-content: flex-start;'}
  }}
  .contact span, .contact a {{
    white-space: nowrap;
  }}
  section {{
    margin-top: 9px;
  }}
  h2 {{
    font-size: 10pt;
    font-weight: 800;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: {variant['accent_hex']};
    border-bottom: 1.5px solid {variant['accent_hex']};
    padding-bottom: 2px;
    margin: 0 0 6px 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  .summary {{
    margin: 0;
    text-align: left;
  }}
  .skill-row {{
    margin-bottom: 3px;
  }}
  .skill-cat {{
    font-weight: 700;
    color: {variant['accent_hex']};
  }}
  .skills-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 6px 10px;
  }}
  .skill-card {{
    background: {variant['tint_hex']};
    border: 1px solid #e5e7eb;
    border-radius: 5px;
    padding: 6px 8px;
    break-inside: avoid;
  }}
  .skill-card-title {{
    font-weight: 700;
    font-size: 8.8pt;
    color: {variant['accent_hex']};
    margin-bottom: 4px;
  }}
  .pill-wrap {{
    display: flex;
    flex-wrap: wrap;
    gap: 3px;
  }}
  .pill {{
    background: #ffffff;
    border: 1px solid #d1d5db;
    border-radius: 999px;
    padding: 1px 6px;
    font-size: 8.2pt;
    color: #1f2937;
  }}
  .entry {{
    margin-bottom: 7px;
    break-inside: avoid;
  }}
  .entry-head {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    gap: 10px;
  }}
  .entry-title {{
    font-weight: 700;
    font-size: 10pt;
    color: #111827;
  }}
  .entry-org {{
    font-size: 9pt;
    font-style: italic;
    color: {variant['secondary_hex']};
  }}
  .entry-period {{
    font-size: 8.8pt;
    font-weight: 700;
    color: {variant['accent_hex']};
    white-space: nowrap;
  }}
  ul {{
    margin: 3px 0 0 0;
    padding-left: 16px;
  }}
  li {{
    margin-bottom: 2px;
  }}
  .project-item {{
    margin-bottom: 6px;
    break-inside: avoid;
  }}
  .project-head {{
    display: flex;
    flex-wrap: wrap;
    align-items: baseline;
    gap: 6px;
  }}
  .project-name {{
    font-weight: 700;
    color: #111827;
  }}
  .project-cat {{
    font-size: 8.2pt;
    background: {variant['tint_hex']};
    color: {variant['accent_hex']};
    padding: 0 5px;
    border-radius: 3px;
    font-weight: 600;
  }}
  .project-url, .project-local {{
    font-size: 8.5pt;
    margin-left: auto;
  }}
  .project-local {{
    color: {variant['secondary_hex']};
    font-style: italic;
  }}
  .project-desc {{
    margin: 2px 0 1px 0;
    font-size: 9.2pt;
  }}
  .project-stack {{
    font-size: 8.4pt;
    color: {variant['secondary_hex']};
  }}
  .edu-row {{
    margin-bottom: 2px;
  }}
  .lang-row {{
    font-size: 9.5pt;
  }}
</style>
</head>
<body>
  <header class="header">
    <h1 class="name">{esc(clean_text(identity['name']))}</h1>
    <div class="subtitle">{esc(clean_text(variant['subtitle']))}</div>
    <div class="contact">{'<span>•</span>'.join(contacts_html)}</div>
  </header>

  <section>
    <h2>Professional Summary</h2>
    <p class="summary">{esc(clean_text(data['summaries'][variant['track']]))}</p>
  </section>

  <section>
    <h2>Core Competencies &amp; Technical Skills</h2>
    <div class="{'skills-grid' if variant['style'] in ('tech', 'creative') else ''}">
      {skills_block}
    </div>
  </section>

  <section>
    <h2>Professional Experience</h2>
    {exp_html}
  </section>

  <section>
    <h2>Selected Projects &amp; Live Web Applications</h2>
    {projs_html}
  </section>

  <section>
    <h2>Education</h2>
    {edu_html}
  </section>

  <section>
    <h2>Courses &amp; Applied Proficiencies</h2>
    <ul>{certs_html}</ul>
  </section>

  <section>
    <h2>Languages</h2>
    <div class="lang-row">{langs_html}</div>
  </section>
</body>
</html>
"""


def main() -> None:
    data = json.loads(DATA_PATH.read_text(encoding="utf-8"))
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    PUBLIC_DOWNLOADS_DIR.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        for variant in VARIANTS:
            slug = variant["slug"]
            docx_path = OUTPUT_DIR / f"{slug}.docx"
            pdf_path = OUTPUT_DIR / f"{slug}.pdf"

            generate_docx(data, variant, docx_path)
            html_content = render_resume_html(data, variant)
            page.set_content(html_content, wait_until="load")
            page.pdf(
                path=str(pdf_path),
                format="A4",
                print_background=True,
                margin={"top": "11mm", "right": "12mm", "bottom": "11mm", "left": "12mm"},
            )

            shutil.copy2(docx_path, PUBLIC_DOWNLOADS_DIR / docx_path.name)
            shutil.copy2(pdf_path, PUBLIC_DOWNLOADS_DIR / pdf_path.name)
            print(f"Generated: {docx_path.name} & {pdf_path.name}")
        browser.close()


if __name__ == "__main__":
    main()
